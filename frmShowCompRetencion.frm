VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmShowCompRetencion 
   Caption         =   "Emision de Documentos de Retencion"
   ClientHeight    =   8400
   ClientLeft      =   345
   ClientTop       =   885
   ClientWidth     =   11610
   Icon            =   "frmShowCompRetencion.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   8400
   ScaleWidth      =   11610
   Begin VB.Frame fraCambiarNumero 
      Caption         =   "Cambiar Número"
      Height          =   1725
      Left            =   3765
      TabIndex        =   17
      Top             =   4005
      Visible         =   0   'False
      Width           =   4200
      Begin VB.TextBox txtNueva_Serie 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   780
         MaxLength       =   4
         TabIndex        =   19
         Top             =   345
         Width           =   600
      End
      Begin VB.TextBox txtNuevo_Numero 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   2355
         MaxLength       =   8
         TabIndex        =   18
         Top             =   345
         Width           =   1650
      End
      Begin FunctionsButtons.FunctButt funcCambiarNumero 
         Height          =   480
         Left            =   1035
         TabIndex        =   22
         Top             =   960
         Width           =   2085
         _ExtentX        =   3678
         _ExtentY        =   847
         Custom          =   $"frmShowCompRetencion.frx":030A
         Orientacion     =   0
         Style           =   1
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1000
         ControlHeigth   =   450
         ControlSeparator=   40
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Serie :"
         Height          =   195
         Left            =   150
         TabIndex        =   21
         Top             =   420
         Width           =   450
      End
      Begin VB.Label Label2 
         Caption         =   "Numero :"
         Height          =   255
         Left            =   1620
         TabIndex        =   20
         Top             =   360
         Width           =   855
      End
   End
   Begin VB.Frame frRango 
      Height          =   1935
      Left            =   2520
      TabIndex        =   11
      Top             =   2880
      Visible         =   0   'False
      Width           =   6615
      Begin VB.TextBox txtNro_Fin 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   4335
         MaxLength       =   8
         TabIndex        =   13
         Top             =   480
         Width           =   1410
      End
      Begin VB.TextBox txtNro_Ini 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   1575
         MaxLength       =   8
         TabIndex        =   12
         Top             =   480
         Width           =   1410
      End
      Begin FunctionsButtons.FunctButt FunctButt3 
         Height          =   480
         Left            =   2280
         TabIndex        =   14
         Top             =   1200
         Width           =   2085
         _ExtentX        =   3678
         _ExtentY        =   847
         Custom          =   $"frmShowCompRetencion.frx":03A3
         Orientacion     =   0
         Style           =   1
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1000
         ControlHeigth   =   450
         ControlSeparator=   40
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Numero Final :"
         Height          =   195
         Left            =   3240
         TabIndex        =   16
         Top             =   495
         Width           =   1020
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Numero Inicial :"
         Height          =   195
         Left            =   360
         TabIndex        =   15
         Top             =   495
         Width           =   1095
      End
   End
   Begin VB.Frame FraBuscar 
      Caption         =   "Opciones de Proceso"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   885
      Left            =   0
      TabIndex        =   7
      Top             =   0
      Width           =   11520
      Begin VB.Frame frDoc 
         BorderStyle     =   0  'None
         Height          =   495
         Left            =   2760
         TabIndex        =   8
         Top             =   240
         Visible         =   0   'False
         Width           =   4335
         Begin VB.TextBox txtNum_Docum 
            BackColor       =   &H00FFFFFF&
            Height          =   285
            Left            =   2415
            MaxLength       =   8
            TabIndex        =   3
            Top             =   120
            Width           =   1530
         End
         Begin VB.TextBox txtSer_Docum 
            BackColor       =   &H00FFFFFF&
            Height          =   285
            Left            =   720
            MaxLength       =   4
            TabIndex        =   2
            Top             =   120
            Width           =   720
         End
         Begin VB.Label Label5 
            Caption         =   "Numero :"
            Height          =   255
            Left            =   1680
            TabIndex        =   10
            Top             =   135
            Width           =   855
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "Serie :"
            Height          =   195
            Left            =   90
            TabIndex        =   9
            Top             =   195
            Width           =   450
         End
      End
      Begin VB.OptionButton optDoc 
         Caption         =   "&Documento"
         Height          =   255
         Left            =   1440
         TabIndex        =   1
         Top             =   360
         Width           =   1215
      End
      Begin VB.OptionButton optPendiente 
         Caption         =   "&Pendiente"
         Height          =   255
         Left            =   240
         TabIndex        =   0
         Top             =   360
         Value           =   -1  'True
         Width           =   1095
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   675
         Left            =   7200
         TabIndex        =   4
         Top             =   150
         Width           =   4170
         _ExtentX        =   7355
         _ExtentY        =   1191
         Custom          =   $"frmShowCompRetencion.frx":043C
         Orientacion     =   0
         Style           =   1
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1000
         ControlHeigth   =   650
         ControlSeparator=   40
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   6540
      Left            =   0
      TabIndex        =   6
      Top             =   945
      Width           =   11520
      _ExtentX        =   20320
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
      Column(1)       =   "frmShowCompRetencion.frx":0586
      Column(2)       =   "frmShowCompRetencion.frx":064E
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmShowCompRetencion.frx":06F2
      FormatStyle(2)  =   "frmShowCompRetencion.frx":082A
      FormatStyle(3)  =   "frmShowCompRetencion.frx":08DA
      FormatStyle(4)  =   "frmShowCompRetencion.frx":098E
      FormatStyle(5)  =   "frmShowCompRetencion.frx":0A66
      FormatStyle(6)  =   "frmShowCompRetencion.frx":0B1E
      FormatStyle(7)  =   "frmShowCompRetencion.frx":0BFE
      FormatStyle(8)  =   "frmShowCompRetencion.frx":0CAA
      ImageCount      =   0
      PrinterProperties=   "frmShowCompRetencion.frx":0D5A
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   675
      Left            =   1320
      TabIndex        =   5
      Top             =   7620
      Width           =   8325
      _ExtentX        =   14684
      _ExtentY        =   1191
      Custom          =   $"frmShowCompRetencion.frx":0F32
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1000
      ControlHeigth   =   650
      ControlSeparator=   40
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   10680
      Top             =   7320
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmShowCompRetencion"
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
Dim strSQL As String
Public sdato As String

Public sdato1 As String
Public sdato2 As String
Public sdato3 As String
Public sdato4 As String
Public sdato5 As String

Private Sub Form_Load()

On Error GoTo dprDepurar
    
iLanguage = CInt(GetSetting("Visuales", "Settings", "Language", "1"))
  
Exit Sub
dprDepurar:
errores err.Number
    
End Sub

Sub Seleecionar_Todo(bSeleccion As Integer)

On Error GoTo errorx

Dim aMess(4), i As Integer
  
GridEX1.MoveFirst

For i = 1 To GridEX1.RowCount

  GridEX1.Value(GridEX1.Columns("Sel").Index) = bSeleccion
  GridEX1.MoveNext

Next i

Exit Sub

errorx:
    errores err.Number
End Sub


Function Valida_Seleccion() As Boolean

On Error GoTo errorx

Dim i As Integer, NextNumber As Integer
  
Valida_Seleccion = False
NextNumber = 0

GridEX1.MoveFirst

For i = 1 To GridEX1.RowCount

  If GridEX1.Value(GridEX1.Columns("Sel").Index) Then
    If NextNumber = 0 Or NextNumber = CInt(Right(GridEX1.Value(GridEX1.Columns("Nro_Retencion").Index), 8)) Then
      Valida_Seleccion = True
      NextNumber = CInt(Right(GridEX1.Value(GridEX1.Columns("Nro_Retencion").Index), 8)) + 1
    Else
      MsgBox "Seleccion No Correlativo", vbInformation, "AIVSO"
      Valida_Seleccion = False
      Exit Function
    End If
  End If
  
  GridEX1.MoveNext

Next i

Exit Function

errorx:
    errores err.Number
End Function


Private Sub Buscar()

On Error GoTo dprDepurar

Dim sSQL As String
Dim oGroup As GridEX20.JSGroup
Dim oFormat As JSFormatStyle

sSQL = "Fi_Muestra_Retenciones_A_Imprimir '" & txtSer_Docum & "','" & txtNum_Docum & "'"

GridEX1.ClearFields

GridEX1.DefaultGroupMode = jgexDGMExpanded
bCargaGRid = False
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sSQL, cCONNECT)

GridEX1.BackColorRowGroup = &H80000005

GridEX1.ColumnHeaderHeight = 500

GridEX1.Columns("Nro_Retencion").Width = 1290
GridEX1.Columns("Nro_Retencion").Caption = "Nro Retencion"

'GridEX1.Columns("Num").Width = 0
'GridEX1.Columns("Num").Caption = "Num"

GridEX1.Columns("Sel").Width = 420
GridEX1.Columns("Nombre").Width = 5250
GridEX1.Columns("Ruc").Width = 1470
GridEX1.Columns("Cod_Moneda").Width = 615
GridEX1.Columns("Cod_Moneda").Caption = "Mon"
GridEX1.Columns("Imp_Total").Width = 945
GridEX1.Columns("Imp_Total").Caption = "Total"
GridEX1.Columns("Imp_Total").Format = "###,###.00"
GridEX1.Columns("Fec_Emidoc").Width = 1065
GridEX1.Columns("Fec_Emidoc").Caption = "Fecha"
GridEX1.Columns("Num_Corre_Certificado").Visible = False

GridEX1.Columns("Sel").ColumnType = jgexCheckBox
GridEX1.Columns("Sel").Visible = True
GridEX1.Columns("Sel").EditType = jgexEditCheckBox
GridEX1.Columns("Sel").Width = 500

GridEX1.DefaultGroupMode = jgexDGMCollapsed

GridEX1.ContinuousScroll = True

Exit Sub
Resume
dprDepurar:
errores err.Number
End Sub

Private Sub Buscar1()

On Error GoTo ErrorImpresion
Dim oo As Object
Dim valor As String
   
    sdato = UCase(EnLetras(Trim(CStr(GridEX1.Value(GridEX1.Columns("Imp_Total").Index)))))
    Set oo = CreateObject("excel.application")

    oo.workbooks.Open vRuta & "\RptCompRetencion.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    
           oo.run "reporte", GridEX1.Value(GridEX1.Columns("Num_Corre_Certificado").Index), sdato, False, strSQL, cCONNECT, sdato1, sdato2
    
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
       
End Sub


Private Sub Form_Unload(Cancel As Integer)
If Not oMDIParent Is Nothing Then oMDIParent.DropWindowList Me.Tag
End Sub

Private Sub funcCambiarNumero_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            GrabarNuevoNumero
        Case "CANCELAR"
            Me.fraCambiarNumero.Visible = False
    End Select
    
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)

On Error GoTo dprDepurar

Dim Msg As Variant

Select Case ActionName
Case "BUSCAR"
  Buscar
Case "MARCAALL"
  If GridEX1.RowCount <> 0 Then Seleecionar_Todo 1
Case "MARCARNONE"
  If GridEX1.RowCount <> 0 Then Seleecionar_Todo 0
Case "MARCARANGE"
  FraBuscar.Enabled = False
  GridEX1.Enabled = False
  FunctButt2.Visible = False
  frRango.Visible = True
End Select

Exit Sub
dprDepurar:
errores err.Number
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
On Error GoTo dprDepurar

Dim Msg As Variant
Select Case ActionName

Case "IMPRIMIR"
    If GridEX1.RowCount = 0 Then Exit Sub
    If Not Valida_Seleccion Then Exit Sub
    Msg = MsgBox("¿Esta seguro de Imprimir estos Documentos?", vbYesNo)
    If Msg = vbNo Then Exit Sub
    Imprime_Retencion True
    Buscar
Case "VISTAPRELIMINAR"
    If GridEX1.RowCount = 0 Then Exit Sub
    'Call Imprimir(GridEX1.Value(GridEX1.Columns("Num_Corre_Certificado").Index), GridEX1.Value(GridEX1.Columns("Imp_Total").Index), False)
Case "RESERVAR"
    Load frmShowRetencionesReservadas
    frmShowRetencionesReservadas.sCod_TipDoc = "RT"
    frmShowRetencionesReservadas.Buscar
    frmShowRetencionesReservadas.Show vbModal
    Set frmShowRetencionesReservadas = Nothing
Case "EXCEL"
    If GridEX1.RowCount = 0 Then Exit Sub
    Call Reporte1
Case "IMPRXLS"
    If GridEX1.RowCount = 0 Then Exit Sub
    If Not Valida_Seleccion Then Exit Sub
    Msg = MsgBox("¿Esta seguro de Imprimir estos Documentos?", vbYesNo)
    If Msg = vbNo Then Exit Sub
    Imprime_Retencion2 True
    Buscar
Case "MODIFICAR"
    Me.txtNueva_Serie = GridEX1.Value(GridEX1.Columns("SER_DOCUM").Index)
    Me.txtNuevo_Numero = GridEX1.Value(GridEX1.Columns("NUM_DOCUM").Index)
    Me.fraCambiarNumero.Visible = True
    Me.txtNueva_Serie.SetFocus
Case "REVSEÑIMP"
    If GridEX1.RowCount = 0 Then Exit Sub
    If Not Valida_Seleccion Then Exit Sub
    Msg = MsgBox("¿Esta seguro de Revertir la Señal de Impresión estos Documentos?", vbYesNo)
    If Msg = vbNo Then Exit Sub
    Revertir_Señal_Impresion
    
Case "DEPOSITAR"

Case "SALIR"
   Unload Me
End Select
'Revertir_Señal_Impresion
Exit Sub
Resume
dprDepurar:
errores err.Number

End Sub

Sub Reporte1()
On Error GoTo ErrorImpresion
Dim oo As Object
Dim valor As String
   
    'Call Imprimir(GridEX1.Value(GridEX1.Columns("Num_Corre_Certificado").Index), GridEX1.Value(GridEX1.Columns("Imp_Total").Index), False)
    'strSql = "RH_Participacion_Utilidades '" & GridEX1.Value(GridEX1.Columns("Cod_fabrica").Index) & "','" & GridEX1.Value(GridEX1.Columns("ano").Index) & "'"

    strSQL = "Fi_Imprimi_Retencion '" & GridEX1.Value(GridEX1.Columns("Num_Corre_Certificado").Index) & "','" & UCase(EnLetras(Trim(CStr(GridEX1.Value(GridEX1.Columns("Imp_Total").Index))))) & "','" & IIf(False, "X", "") & "'"
    sdato = UCase(EnLetras(Trim(CStr(GridEX1.Value(GridEX1.Columns("Imp_Total").Index)))))
    Set oo = CreateObject("excel.application")

    oo.workbooks.Open vRuta & "\RptCompRetencion.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    
           oo.run "reporte", GridEX1.Value(GridEX1.Columns("Num_Corre_Certificado").Index), sdato, False, strSQL, cCONNECT
    
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler err, "Reporte"

End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim i As Integer

Select Case ActionName

Case Is = "ACEPTAR"

  Seleecionar_Todo (0)
  
  GridEX1.MoveFirst
  
  For i = 1 To GridEX1.RowCount
  
    If CInt(Right(GridEX1.Value(GridEX1.Columns("Nro_Retencion").Index), 8)) >= CInt(txtNro_Ini) And CInt(Right(GridEX1.Value(GridEX1.Columns("Nro_Retencion").Index), 8)) <= CInt(txtNro_Fin) Then
      GridEX1.Value(GridEX1.Columns("Sel").Index) = 1
      GridEX1.MoveNext
    End If
  
  Next i
  
  FunctButt3_ActionClick 0, 0, "CANCELAR"
  
Case Is = "CANCELAR"
  FraBuscar.Enabled = True
  GridEX1.Enabled = True
  FunctButt2.Visible = True
  frRango.Visible = False
End Select
End Sub

Private Sub GridEX1_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
Select Case ColIndex
  Case Is = GridEX1.Columns("SEL").Index
    Cancel = False
  Case Else
    Cancel = True
  End Select
End Sub

Private Sub GridEX1_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
    Dim ocol As JSColumn
    Dim oRow As JSRowData
    Dim vCurrentRow As Variant
    Dim oRowGroup As JSRowData
    Dim sProveedor As String, strSQL As String
End Sub

Private Sub GridEX1_RowFormat(RowBuffer As GridEX20.JSRowData)
Dim strGroupCaption As String

If RowBuffer.RowType = jgexRowTypeGroupHeader Then
    strGroupCaption = RTrim(RowBuffer.GroupCaption) & " (" & RowBuffer.RecordCount & " Documentos " & "" & ") "
    RowBuffer.GroupCaption = strGroupCaption
End If
    
End Sub

Private Sub Imprime_Retencion(Tipo As Boolean)

'On Error GoTo errorx
'
'Dim sSQL As String, Num_Corre As String, Rs As New ADODB.Recordset
'Dim aMess(4), i As Integer
'
'    GridEX1.MoveFirst
'    For i = 1 To GridEX1.RowCount
'      If GridEX1.Value(GridEX1.Columns("SEL").Index) Then
'
'        If Imprimir(GridEX1.Value(GridEX1.Columns("Num_Corre_Certificado").Index), GridEX1.Value(GridEX1.Columns("Imp_Total").Index), True) = False Then
'          MsgBox "Problemas de Impresion con la Retencion Nr " & GridEX1.Columns("Nro_Retencion"), vbInformation, "ERROR"
'          Buscar
'          Exit Sub
'        End If
'
'      End If
'      GridEX1.MoveNext
'    Next i
'
'    Buscar
'
'Exit Sub
'Resume
'errorx:
'    ErrorHandler err, "Autoriza Documentos"
End Sub

Private Sub Imprime_Retencion2(Tipo As Boolean)

On Error GoTo errorx

Dim sSQL As String, Num_Corre As String, Rs As New ADODB.Recordset
Dim aMess(4), i As Integer

sdato1 = ""
sdato2 = ""
  
    GridEX1.MoveFirst
    For i = 1 To GridEX1.RowCount
      If GridEX1.Value(GridEX1.Columns("SEL").Index) Then
      
        sdato3 = Trim(GridEX1.Value(GridEX1.Columns("Num_Corre_Certificado").Index) & ",")
        sdato1 = Trim(sdato1) + Trim(sdato3)
    
        sdato4 = Trim(UCase(EnLetras(Trim(CStr(GridEX1.Value(GridEX1.Columns("Imp_Total").Index))))) & ",")
        sdato2 = sdato2 + sdato4
        
         sdato5 = Trim(GridEX1.Value(GridEX1.Columns("Num").Index))
        Buscar1
        Grabar
      End If
      GridEX1.MoveNext
    Next i
    
    
    
Exit Sub
Resume
errorx:
    ErrorHandler err, "Autoriza Documentos"
End Sub
Private Sub Revertir_Señal_Impresion()
On Error GoTo err

Dim strSQL As String, Rs As New ADODB.Recordset, i As Integer
  
    GridEX1.MoveFirst
    For i = 1 To GridEX1.RowCount
      If GridEX1.Value(GridEX1.Columns("SEL").Index) Then
         strSQL = "FI_Revertir_Señal_Impresion_Certificado_Retencion " & Trim(GridEX1.Value(GridEX1.Columns("Num_Corre_Certificado").Index)) & ""
         Call ExecuteSQL(cCONNECT, strSQL)
      End If
      GridEX1.MoveNext
    Next i
    
    Mensaje kMESSAGE_INF_PROCESS_SATISFACTO

            
Exit Sub
err:
    ErrorHandler err, "Autoriza Documentos"
End Sub


Sub Grabar()
 
Dim Rs As New ADODB.Recordset

strSQL = "FI_MARCAR_CERTIFICADO_IMPRESO " & GridEX1.Value(GridEX1.Columns("Num_Corre_Certificado").Index) & ""
        
Call ExecuteSQL(cCONNECT, strSQL)

End Sub

Private Sub optDoc_Click()
  frDoc.Visible = True
  txtSer_Docum.SetFocus
End Sub

Private Sub optPendiente_Click()
  txtSer_Docum = ""
  txtNum_Docum = ""
  frDoc.Visible = False
End Sub

Private Sub txtNro_Fin_GotFocus()
  SendKeys "{HOME}+{END}"
End Sub

Private Sub txtNro_Fin_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
  If KeyAscii >= 48 And KeyAscii <= 57 _
    Or KeyAscii = 8 Or KeyAscii = 13 Then Else KeyAscii = 0
End Sub

Private Sub txtNro_Fin_LostFocus()
  txtNro_Fin = Format(txtNro_Fin, "00000000")
End Sub

Private Sub txtNro_Ini_GotFocus()
  SendKeys "{HOME}+{END}"
End Sub

Private Sub txtNro_Ini_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
  If KeyAscii >= 48 And KeyAscii <= 57 _
    Or KeyAscii = 8 Or KeyAscii = 13 Then Else KeyAscii = 0
End Sub

Private Sub txtNro_Ini_LostFocus()
  txtNro_Ini = Format(txtNro_Ini, "00000000")
End Sub

Private Sub txtNueva_Serie_GotFocus()
    SelectionText txtNueva_Serie
End Sub

Private Sub txtNueva_Serie_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
       
        If Left(UCase(txtNueva_Serie), 1) = "R" Then
           txtNueva_Serie = UCase(Left(txtNueva_Serie, 1) + Format(mid(txtNueva_Serie, 2, 20), "000"))
        Else
           txtNueva_Serie = Format(txtNueva_Serie, "000")
        End If
    
        'txtNueva_Serie = StrZero(txtNueva_Serie, 3)
        txtNuevo_Numero.SetFocus
    End If
End Sub

Private Sub txtNuevo_Numero_GotFocus()
    SelectionText txtNuevo_Numero
End Sub

Private Sub txtNuevo_Numero_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        txtNuevo_Numero = StrZero(txtNuevo_Numero, 8)
        funcCambiarNumero.SetFocus
    End If
End Sub

Private Sub txtNum_Docum_GotFocus()
  SendKeys "{HOME}+{END}"
End Sub

Private Sub txtNum_Docum_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
  If KeyAscii >= 48 And KeyAscii <= 57 _
    Or KeyAscii = 8 Or KeyAscii = 13 Then Else KeyAscii = 0
End Sub

Private Sub txtNum_Docum_LostFocus()
  txtNum_Docum = Format(txtNum_Docum, "00000000")
End Sub

Private Sub txtSer_Docum_GotFocus()
  SendKeys "{HOME}+{END}"
End Sub

Private Sub txtSer_Docum_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
  If KeyAscii >= 48 And KeyAscii <= 57 _
    Or KeyAscii = 8 Or KeyAscii = 13 Then Else KeyAscii = 0
End Sub

Private Sub txtSer_Docum_LostFocus()
    If Left(UCase(txtSer_Docum), 1) = "R" Then
       txtSer_Docum = UCase(Left(txtSer_Docum, 1) + Format(mid(txtSer_Docum, 2, 20), "000"))
    Else
       txtSer_Docum = Format(txtSer_Docum, "000")
    End If
End Sub


Private Sub GrabarNuevoNumero()
On Error GoTo errx

ExecuteCommandSQL cCONNECT, "CN_CAMBIA_NUMERO_CERTIFICADO '" & GridEX1.Value(GridEX1.Columns("NUM_CORRE_CERTIFICADO").Index) & "','" & txtNueva_Serie & "','" & txtNuevo_Numero & "'"
Me.fraCambiarNumero.Visible = False
Buscar


Exit Sub
errx:
    errores err.Number
End Sub


