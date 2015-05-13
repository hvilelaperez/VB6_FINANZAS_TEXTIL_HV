VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.ocx"
Begin VB.Form FrmGeneraMovBancarioDataBanco 
   Caption         =   "Generar Mov. Bancario - Integración Banco"
   ClientHeight    =   7245
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   13590
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   7245
   ScaleWidth      =   13590
   StartUpPosition =   3  'Windows Default
   Begin GridEX20.GridEX grxDatos 
      Height          =   1815
      Left            =   3450
      TabIndex        =   15
      Top             =   4155
      Visible         =   0   'False
      Width           =   9255
      _ExtentX        =   16325
      _ExtentY        =   3201
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "FrmGeneraMovBancarioDataBanco.frx":0000
      Column(2)       =   "FrmGeneraMovBancarioDataBanco.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "FrmGeneraMovBancarioDataBanco.frx":016C
      FormatStyle(2)  =   "FrmGeneraMovBancarioDataBanco.frx":02A4
      FormatStyle(3)  =   "FrmGeneraMovBancarioDataBanco.frx":0354
      FormatStyle(4)  =   "FrmGeneraMovBancarioDataBanco.frx":0408
      FormatStyle(5)  =   "FrmGeneraMovBancarioDataBanco.frx":04E0
      FormatStyle(6)  =   "FrmGeneraMovBancarioDataBanco.frx":0598
      ImageCount      =   0
      PrinterProperties=   "FrmGeneraMovBancarioDataBanco.frx":0678
   End
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   4980
      Left            =   120
      TabIndex        =   12
      Top             =   1320
      Width           =   13335
      Begin GridEX20.GridEX GridEX1 
         Height          =   4575
         Left            =   120
         TabIndex        =   8
         Top             =   240
         Width           =   13095
         _ExtentX        =   23098
         _ExtentY        =   8070
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         RecordNavigator =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         MethodHoldFields=   -1  'True
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         ColumnsCount    =   2
         Column(1)       =   "FrmGeneraMovBancarioDataBanco.frx":0850
         Column(2)       =   "FrmGeneraMovBancarioDataBanco.frx":0918
         FormatStylesCount=   6
         FormatStyle(1)  =   "FrmGeneraMovBancarioDataBanco.frx":09BC
         FormatStyle(2)  =   "FrmGeneraMovBancarioDataBanco.frx":0AF4
         FormatStyle(3)  =   "FrmGeneraMovBancarioDataBanco.frx":0BA4
         FormatStyle(4)  =   "FrmGeneraMovBancarioDataBanco.frx":0C58
         FormatStyle(5)  =   "FrmGeneraMovBancarioDataBanco.frx":0D30
         FormatStyle(6)  =   "FrmGeneraMovBancarioDataBanco.frx":0DE8
         ImageCount      =   0
         PrinterProperties=   "FrmGeneraMovBancarioDataBanco.frx":0EC8
      End
   End
   Begin VB.Frame Frame2 
      Appearance      =   0  'Flat
      Caption         =   " Datos del Movimiento Bancario "
      ForeColor       =   &H80000008&
      Height          =   1245
      Left            =   120
      TabIndex        =   2
      Top             =   45
      Width           =   13335
      Begin MSComCtl2.DTPicker DptFec_Desde 
         Height          =   300
         Left            =   945
         TabIndex        =   6
         Top             =   780
         Width           =   1320
         _ExtentX        =   2328
         _ExtentY        =   529
         _Version        =   393216
         Format          =   123994113
         CurrentDate     =   44120
      End
      Begin VB.CommandButton cmdBuscar 
         BackColor       =   &H00C0C0C0&
         Caption         =   "&BUSCAR"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   555
         Left            =   11730
         Picture         =   "FrmGeneraMovBancarioDataBanco.frx":10A0
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   405
         Width           =   1450
      End
      Begin VB.TextBox txtCuenta_Cod 
         Alignment       =   2  'Center
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   6840
         MaxLength       =   3
         TabIndex        =   3
         Top             =   360
         Width           =   720
      End
      Begin VB.TextBox txtCuenta_Des 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   7590
         MaxLength       =   30
         TabIndex        =   5
         Top             =   360
         Width           =   3855
      End
      Begin VB.TextBox txtBanco_Cod 
         Alignment       =   2  'Center
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   945
         MaxLength       =   3
         TabIndex        =   0
         Top             =   360
         Width           =   720
      End
      Begin VB.TextBox txtBanco_Des 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1695
         MaxLength       =   30
         TabIndex        =   1
         Top             =   360
         Width           =   3720
      End
      Begin MSComCtl2.DTPicker DptFec_Hasta 
         Height          =   300
         Left            =   4110
         TabIndex        =   7
         Top             =   780
         Width           =   1320
         _ExtentX        =   2328
         _ExtentY        =   529
         _Version        =   393216
         Format          =   123994113
         CurrentDate     =   44120
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Hasta :"
         Height          =   195
         Index           =   3
         Left            =   3375
         TabIndex        =   14
         Top             =   825
         Width           =   510
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Desde :"
         Height          =   195
         Index           =   2
         Left            =   240
         TabIndex        =   13
         Top             =   825
         Width           =   555
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Cuenta :"
         Height          =   195
         Index           =   0
         Left            =   6000
         TabIndex        =   11
         Top             =   375
         Width           =   600
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Banco :"
         Height          =   195
         Index           =   1
         Left            =   240
         TabIndex        =   10
         Top             =   370
         Width           =   555
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   630
      Left            =   4950
      TabIndex        =   9
      Top             =   6480
      Width           =   4215
      _ExtentX        =   7435
      _ExtentY        =   1111
      Custom          =   $"FrmGeneraMovBancarioDataBanco.frx":11A2
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   2050
      ControlHeigth   =   600
      ControlSeparator=   70
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   8925
      Top             =   6795
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   1560
      Top             =   6330
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmGeneraMovBancarioDataBanco"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo As String
Public DESCRIPCION As String
Public TipoAdd As String
Public sTipo As String
Dim strSQL As String

Private Sub cmdBuscar_Click()
    Call Mostrar_Datos
End Sub
Private Sub Mostrar_Datos()
Dim strSQL As String
On Error GoTo Fin
    
    If Len(txtBanco_Cod) = 0 Or Len(txtCuenta_Cod) = 0 Then Exit Sub
    
    strSQL = "EXEC FI_Muestra_Movimiento_Bancario_Generado_Data_Banco '$','$','$','$'"
    strSQL = VBsprintf(strSQL, txtBanco_Cod.Text, txtCuenta_Cod.Text, DptFec_Desde.Value, DptFec_Hasta.Value)
    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    Call Formato_Grilla
    
Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub
Private Sub Formato_Grilla()
With GridEX1
    .Columns("Num_Transaccion").Width = 0
    .Columns("Sec_Operacion").Width = 0
    .Columns("Fec_Operacion").Width = 1400
    .Columns("Transaccion").Width = 3500
    .Columns("Importe").Width = 1000
    .Columns("Anexo").Width = 5370
    .Columns("Conciliado").Width = 0
    .Columns("Nro_Cheque").Width = 1500

    .Columns("Num_Transaccion").HeaderAlignment = jgexAlignCenter
    .Columns("Sec_Operacion").HeaderAlignment = jgexAlignCenter
    .Columns("Fec_Operacion").HeaderAlignment = jgexAlignCenter
    .Columns("Transaccion").HeaderAlignment = jgexAlignCenter
    .Columns("Importe").HeaderAlignment = jgexAlignCenter
    .Columns("Anexo").HeaderAlignment = jgexAlignCenter
    .Columns("Conciliado").HeaderAlignment = jgexAlignCenter
    .Columns("Nro_Cheque").HeaderAlignment = jgexAlignCenter
    
    .Columns("Num_Transaccion").TextAlignment = jgexAlignCenter
    .Columns("Sec_Operacion").TextAlignment = jgexAlignCenter
    .Columns("Fec_Operacion").TextAlignment = jgexAlignCenter
    .Columns("Transaccion").TextAlignment = jgexAlignLeft
    .Columns("Importe").TextAlignment = jgexAlignRight
    .Columns("Anexo").TextAlignment = jgexAlignLeft
    .Columns("Conciliado").TextAlignment = jgexAlignCenter
    .Columns("Nro_Cheque").TextAlignment = jgexAlignCenter
    
    .Columns("Fec_Operacion").Caption = "Fec. Operacion"
    .Columns("Nro_Cheque").Caption = "Nro. Cheque"

    .Columns("Importe").Format = "#,##0.00"
End With
End Sub


Private Sub Form_Load()
DptFec_Desde.Value = Date - 90
DptFec_Hasta.Value = Date
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Dim xCod_Banco_SUNAT As String
    Select Case ActionName
    Case "GUARDAR"

        If Len(txtBanco_Cod) = 0 Or Len(txtCuenta_Cod) = 0 Then Exit Sub
        
        strSQL = "SELECT Cod_Banco_SUNAT FROM Tg_Banco where Cod_Banco='" & txtBanco_Cod.Text & "'"
        
        xCod_Banco_SUNAT = Trim(DevuelveCampo(strSQL, cCONNECT))
        
        If xCod_Banco_SUNAT = "02" Then
            Call Cargar_Archivo_BCP
        ElseIf xCod_Banco_SUNAT = "03" Then
            Call Cargar_Archivo_INTERBANK
        ElseIf xCod_Banco_SUNAT = "09" Then
            Call Cargar_Archivo_SCOTIABANK
        ElseIf xCod_Banco_SUNAT = "11" Then
            Call Cargar_Archivo_BBVA
        ElseIf xCod_Banco_SUNAT = "35" Then
            Call Cargar_Archivo_FINANCIERO
        ElseIf xCod_Banco_SUNAT = "38" Then
            Call Cargar_Archivo_BIF
        Else
            MsgBox "No existe Formato definido en el sistema para el banco", vbexclamtion, Me.Caption
        End If
    
    Case "SALIR"
         Unload Me

    End Select
End Sub

Private Sub txtBanco_Cod_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       Call Busca_Opcion("Cod_Banco", "Nom_Banco", " TG_Banco Where len(rtrim(Nom_Banco))>0 and Flg_Operativo = '*' and ", txtBanco_Cod, txtBanco_Des, 1, Me)
    End If
End Sub
Private Sub txtBanco_Des_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       Call Busca_Opcion("Cod_Banco", "Nom_Banco", " TG_Banco Where Flg_Operativo = '*' and ", txtBanco_Cod, txtBanco_Des, 2, Me)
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
  If KeyAscii = 13 Then cmdBuscar.SetFocus
End Sub
Private Sub Cargar_Archivo_BCP()
    On Error GoTo Mensaje
    Dim rs As New ADODB.Recordset
    Dim Monto_Total As Double
    Dim Total_Registros As Integer
    Dim sSQL As String
    
    Dim aCampos(2) As Variant
    Dim aValores(2) As Variant

    aCampos(0) = "FECHA"
    aCampos(1) = "DESCIPCION"
    aCampos(2) = "MONTO"

    With rs
        .CursorType = adOpenDynamic
        With .Fields
            .Append "FECHA", adVarChar, 1000, adFldIsNullable
            .Append "DESCIPCION", adVarChar, 100, adFldIsNullable
            .Append "MONTO", adVarChar, 50, adFldIsNullable
        End With
        .Open
    End With

    Dim ARCHIVO As String
    CommonDialog1.DialogTitle = "Seleccione un archivo excel - BCP"
    CommonDialog1.Filter = "Archivo excel|*.xlsx|Archivo excel 97-2003|*.xls"
    
    'dialogBuscar.InitDir = ruta
    CommonDialog1.FileName = ""
    CommonDialog1.CancelError = False
    CommonDialog1.ShowOpen
    ARCHIVO = CommonDialog1.FileName
    
    If ARCHIVO = "" Then
        MsgBox "Ningun Archivo Seleccionado", vbInformation, "Mensaje del Sistema"
        Exit Sub
    End If
    Dim oExcel As Object
    Dim oWorkbooks As Object
    Set oExcel = CreateObject("Excel.Application")
    Set oWorkbooks = oExcel.Workbooks.Add()
   
    oExcel.Application.Workbooks.Open FileName:=ARCHIVO
    Total_Registros = 0: Monto_Total = 0
    Fila_Inicial = 0
    Fila_Final = 0
    For X = 1 To 500
        If Len(Trim(oExcel.ActiveSheet.Range("A" & X))) > 0 Then
           Fila_Final = X
           If Fila_Inicial = 0 Then Fila_Inicial = X
        End If
    Next
    
    If Fila_Final > 0 Then
        For X = Fila_Inicial + 1 To Fila_Final
            If Len(Trim(oExcel.ActiveSheet.Range("A" & X))) > 0 And Len(Trim(oExcel.ActiveSheet.Range("C" & X))) > 0 And Left(UCase(Trim(oExcel.ActiveSheet.Range("D" & X))), 5) <> "MONTO" Then
               aValores(0) = Format(oExcel.ActiveSheet.Range("A" & X), "DD/MM/YYYY")
               aValores(1) = Trim(oExcel.ActiveSheet.Range("C" & X))
               aValores(2) = Format(CDbl(Trim(oExcel.ActiveSheet.Range("D" & X))) * -1, "#####0.00")
               Total_Registros = Total_Registros + 1
                
               rs.AddNew aCampos, aValores
               rs.Update
            End If
        Next
    End If
    
    Set grxDatos.ADORecordset = rs
    oExcel.DisplayAlerts = False
    oExcel.ActiveWorkbook.Close
    oExcel.Quit
    Set oExcel = Nothing
    
    Dim vRegistro As String
    
    grxDatos.MoveFirst
    For I = 1 To Total_Registros '--grxDatos.RowCount
        If Len(grxDatos.Value(grxDatos.Columns("FECHA").Index)) = 10 And (grxDatos.Value(grxDatos.Columns("MONTO").Index)) > 0 Then
           vRegistro = vRegistro & grxDatos.Value(grxDatos.Columns("FECHA").Index) & "-" & grxDatos.Value(grxDatos.Columns("DESCIPCION").Index) & "-" & grxDatos.Value(grxDatos.Columns("MONTO").Index) & "|"
        End If
        grxDatos.MoveNext
    Next
    grxDatos.MoveFirst
    
    sSQL = "exec Fi_Genera_Movimiento_Bancario_Data_Banco_Masivo '$','$','$'"
    sSQL = VBsprintf(sSQL, txtBanco_Cod.Text, txtCuenta_Cod.Text, vRegistro)
    ExecuteSQL cCONNECT, sSQL
    
    MsgBox "Proceso Culminado Correctamente..", vbInformation, Me.Caption
    
    Call Mostrar_Datos
        
    Exit Sub
Mensaje:
    MsgBox err.Description, vbCritical, Me.Caption
End Sub
Private Sub Cargar_Archivo_SCOTIABANK()
    On Error GoTo Mensaje
    Dim rs As New ADODB.Recordset
    Dim Monto_Total As Double
    Dim Total_Registros As Integer
    Dim sSQL As String
    
    Dim aCampos(2) As Variant
    Dim aValores(2) As Variant

    aCampos(0) = "FECHA"
    aCampos(1) = "DESCIPCION"
    aCampos(2) = "MONTO"

    With rs
        .CursorType = adOpenDynamic
        With .Fields
            .Append "FECHA", adVarChar, 1000, adFldIsNullable
            .Append "DESCIPCION", adVarChar, 100, adFldIsNullable
            .Append "MONTO", adVarChar, 50, adFldIsNullable
        End With
        .Open
    End With

    Dim ARCHIVO As String
    CommonDialog1.DialogTitle = "Seleccione un archivo excel - SCOTIABANK"
    CommonDialog1.Filter = "Archivo excel|*.xlsx|Archivo excel 97-2003|*.xls"
    
    'dialogBuscar.InitDir = ruta
    CommonDialog1.FileName = ""
    CommonDialog1.CancelError = False
    CommonDialog1.ShowOpen
    ARCHIVO = CommonDialog1.FileName
    
    If ARCHIVO = "" Then
        MsgBox "Ningun Archivo Seleccionado", vbInformation, "Mensaje del Sistema"
        Exit Sub
    End If
    Dim oExcel As Object
    Dim oWorkbooks As Object
    Set oExcel = CreateObject("Excel.Application")
    Set oWorkbooks = oExcel.Workbooks.Add()
   
    oExcel.Application.Workbooks.Open FileName:=ARCHIVO
    Total_Registros = 0: Monto_Total = 0
    Fila_Inicial = 0
    Fila_Final = 0
    For X = 1 To 500
        If Len(Trim(oExcel.ActiveSheet.Range("A" & X))) > 0 And Len(Trim(oExcel.ActiveSheet.Range("B" & X))) > 0 And Len(Trim(oExcel.ActiveSheet.Range("C" & X))) > 0 Then
           Fila_Final = X
           If Fila_Inicial = 0 Then Fila_Inicial = X
        End If
    Next
    
    If Fila_Final > 0 Then
        For X = Fila_Inicial + 1 To Fila_Final
            If Len(Trim(oExcel.ActiveSheet.Range("A" & X))) > 0 And Len(Trim(oExcel.ActiveSheet.Range("B" & X))) > 0 And Left(UCase(Trim(oExcel.ActiveSheet.Range("C" & X))), 7) <> "IMPORTE" Then
               aValores(0) = Format(oExcel.ActiveSheet.Range("A" & X), "DD/MM/YYYY")
               aValores(1) = Trim(oExcel.ActiveSheet.Range("B" & X))
               aValores(2) = Format(CDbl(Trim(oExcel.ActiveSheet.Range("C" & X))) * -1, "#####0.00")
               Total_Registros = Total_Registros + 1
                
               rs.AddNew aCampos, aValores
               rs.Update
            End If
        Next
    End If
    
    Set grxDatos.ADORecordset = rs
    oExcel.DisplayAlerts = False
    oExcel.ActiveWorkbook.Close
    oExcel.Quit
    Set oExcel = Nothing
    
    Dim vRegistro As String
    
    grxDatos.MoveFirst
    For I = 1 To Total_Registros '--grxDatos.RowCount
        If Len(grxDatos.Value(grxDatos.Columns("FECHA").Index)) = 10 And (grxDatos.Value(grxDatos.Columns("MONTO").Index)) > 0 Then
           vRegistro = vRegistro & grxDatos.Value(grxDatos.Columns("FECHA").Index) & "-" & grxDatos.Value(grxDatos.Columns("DESCIPCION").Index) & "-" & grxDatos.Value(grxDatos.Columns("MONTO").Index) & "|"
        End If
        grxDatos.MoveNext
    Next
    grxDatos.MoveFirst
    
    sSQL = "exec Fi_Genera_Movimiento_Bancario_Data_Banco_Masivo '$','$','$'"
    sSQL = VBsprintf(sSQL, txtBanco_Cod.Text, txtCuenta_Cod.Text, vRegistro)
    ExecuteSQL cCONNECT, sSQL
    
    MsgBox "Proceso Culminado Correctamente..", vbInformation, Me.Caption
    
    Call Mostrar_Datos
        
    Exit Sub
Mensaje:
    MsgBox err.Description, vbCritical, Me.Caption
End Sub
Private Sub Cargar_Archivo_BBVA()
    On Error GoTo Mensaje
    Dim rs As New ADODB.Recordset
    Dim Monto_Total As Double
    Dim Total_Registros As Integer
    Dim sSQL As String
    Dim xPosFinal As Integer
    
    Dim aCampos(2) As Variant
    Dim aValores(2) As Variant

    aCampos(0) = "FECHA"
    aCampos(1) = "DESCIPCION"
    aCampos(2) = "MONTO"

    With rs
        .CursorType = adOpenDynamic
        With .Fields
            .Append "FECHA", adVarChar, 1000, adFldIsNullable
            .Append "DESCIPCION", adVarChar, 100, adFldIsNullable
            .Append "MONTO", adVarChar, 50, adFldIsNullable
        End With
        .Open
    End With

    Dim ARCHIVO As String
    CommonDialog1.DialogTitle = "Seleccione un archivo excel - BBVA"
    CommonDialog1.Filter = "Archivo excel|*.xlsx|Archivo excel 97-2003|*.xls"
    
    'dialogBuscar.InitDir = ruta
    CommonDialog1.FileName = ""
    CommonDialog1.CancelError = False
    CommonDialog1.ShowOpen
    ARCHIVO = CommonDialog1.FileName
    
    If ARCHIVO = "" Then
        MsgBox "Ningun Archivo Seleccionado", vbInformation, "Mensaje del Sistema"
        Exit Sub
    End If
    Dim oExcel As Object
    Dim oWorkbooks As Object
    Set oExcel = CreateObject("Excel.Application")
    Set oWorkbooks = oExcel.Workbooks.Add()
   
    oExcel.Application.Workbooks.Open FileName:=ARCHIVO
    Total_Registros = 0: Monto_Total = 0
    Fila_Inicial = 0
    Fila_Final = 0
    For X = 1 To 500
        If Len(Trim(oExcel.ActiveSheet.Range("A" & X))) > 0 Then
           Fila_Final = X
           If Fila_Inicial = 0 Then Fila_Inicial = X
        End If
    Next
    
    If Fila_Final > 0 Then
        For X = Fila_Inicial + 1 To Fila_Final
            If Len(Trim(oExcel.ActiveSheet.Range("A" & X))) > 0 And Len(Trim(oExcel.ActiveSheet.Range("E" & X))) > 0 And Left(UCase(Trim(oExcel.ActiveSheet.Range("F" & X))), 7) <> "IMPORTE" And Left(UCase(Trim(oExcel.ActiveSheet.Range("G" & X))), 7) <> "OFICINA" And Len(Trim(oExcel.ActiveSheet.Range("G" & X))) > 0 Then
               aValores(0) = Format(oExcel.ActiveSheet.Range("A" & X), "DD/MM/YYYY")
               aValores(1) = UCase(Trim(oExcel.ActiveSheet.Range("E" & X)))
               aValores(2) = Format(CDbl(Trim(oExcel.ActiveSheet.Range("F" & X))) * -1, "#####0.00")
               Total_Registros = Total_Registros + 1
                
               rs.AddNew aCampos, aValores
               rs.Update
            End If
        Next
    End If
    
    Set grxDatos.ADORecordset = rs
    oExcel.DisplayAlerts = False
    oExcel.ActiveWorkbook.Close
    oExcel.Quit
    Set oExcel = Nothing
    
    Dim vRegistro As String
    
    grxDatos.MoveFirst
    For I = 1 To Total_Registros '--grxDatos.RowCount
        If Len(grxDatos.Value(grxDatos.Columns("FECHA").Index)) = 10 And (grxDatos.Value(grxDatos.Columns("MONTO").Index)) > 0 Then
           vRegistro = vRegistro & grxDatos.Value(grxDatos.Columns("FECHA").Index) & "-" & grxDatos.Value(grxDatos.Columns("DESCIPCION").Index) & "-" & grxDatos.Value(grxDatos.Columns("MONTO").Index) & "|"
        End If
        grxDatos.MoveNext
    Next
    grxDatos.MoveFirst
    
    sSQL = "exec Fi_Genera_Movimiento_Bancario_Data_Banco_Masivo '$','$','$'"
    sSQL = VBsprintf(sSQL, txtBanco_Cod.Text, txtCuenta_Cod.Text, vRegistro)
    ExecuteSQL cCONNECT, sSQL
    
    MsgBox "Proceso Culminado Correctamente..", vbInformation, Me.Caption
    
    Call Mostrar_Datos
        
    Exit Sub
Mensaje:
    MsgBox err.Description, vbCritical, Me.Caption
End Sub

Private Sub Cargar_Archivo_INTERBANK()
    On Error GoTo Mensaje
    Dim rs As New ADODB.Recordset
    Dim Monto_Total As Double
    Dim Total_Registros As Integer
    Dim sSQL As String
    
    Dim aCampos(2) As Variant
    Dim aValores(2) As Variant

    aCampos(0) = "FECHA"
    aCampos(1) = "DESCIPCION"
    aCampos(2) = "MONTO"

    With rs
        .CursorType = adOpenDynamic
        With .Fields
            .Append "FECHA", adVarChar, 1000, adFldIsNullable
            .Append "DESCIPCION", adVarChar, 100, adFldIsNullable
            .Append "MONTO", adVarChar, 50, adFldIsNullable
        End With
        .Open
    End With

    Dim ARCHIVO As String
    CommonDialog1.DialogTitle = "Seleccione un archivo excel - INTERBANK"
    CommonDialog1.Filter = "Archivo excel|*.xlsx|Archivo excel 97-2003|*.xls"
    
    'dialogBuscar.InitDir = ruta
    CommonDialog1.FileName = ""
    CommonDialog1.CancelError = False
    CommonDialog1.ShowOpen
    ARCHIVO = CommonDialog1.FileName
    
    If ARCHIVO = "" Then
        MsgBox "Ningun Archivo Seleccionado", vbInformation, "Mensaje del Sistema"
        Exit Sub
    End If
    Dim oExcel As Object
    Dim oWorkbooks As Object
    Set oExcel = CreateObject("Excel.Application")
    Set oWorkbooks = oExcel.Workbooks.Add()
   
    oExcel.Application.Workbooks.Open FileName:=ARCHIVO
    Total_Registros = 0: Monto_Total = 0
    Fila_Inicial = 0
    Fila_Final = 0
    For X = 1 To 500
        If Len(Trim(oExcel.ActiveSheet.Range("B" & X))) > 0 And Len(Trim(oExcel.ActiveSheet.Range("C" & X))) > 0 And Len(Trim(oExcel.ActiveSheet.Range("E" & X))) > 0 Then
           Fila_Final = X
           If Fila_Inicial = 0 Then Fila_Inicial = X
        End If
    Next
    
    If Fila_Final > 0 Then
        For X = Fila_Inicial + 1 To Fila_Final
            If Len(Trim(oExcel.ActiveSheet.Range("B" & X))) > 0 And Len(Trim(oExcel.ActiveSheet.Range("E" & X))) > 0 And Len(Trim(oExcel.ActiveSheet.Range("H" & X))) > 0 And Left(UCase(Trim(oExcel.ActiveSheet.Range("H" & X))), 5) <> "CARGO" Then
               aValores(0) = Format(oExcel.ActiveSheet.Range("B" & X), "DD/MM/YYYY")
               aValores(1) = Trim(oExcel.ActiveSheet.Range("E" & X))
               aValores(2) = Format(CDbl(Trim(oExcel.ActiveSheet.Range("H" & X))) * -1, "#####0.00")
               Total_Registros = Total_Registros + 1
                
               rs.AddNew aCampos, aValores
               rs.Update
            End If
        Next
    End If
    
    Set grxDatos.ADORecordset = rs
    oExcel.DisplayAlerts = False
    oExcel.ActiveWorkbook.Close
    oExcel.Quit
    Set oExcel = Nothing
    
    Dim vRegistro As String
    
    grxDatos.MoveFirst
    For I = 1 To Total_Registros '--grxDatos.RowCount
        If Len(grxDatos.Value(grxDatos.Columns("FECHA").Index)) = 10 And (grxDatos.Value(grxDatos.Columns("MONTO").Index)) > 0 Then
           vRegistro = vRegistro & grxDatos.Value(grxDatos.Columns("FECHA").Index) & "-" & grxDatos.Value(grxDatos.Columns("DESCIPCION").Index) & "-" & grxDatos.Value(grxDatos.Columns("MONTO").Index) & "|"
        End If
        grxDatos.MoveNext
    Next
    grxDatos.MoveFirst
    
    sSQL = "exec Fi_Genera_Movimiento_Bancario_Data_Banco_Masivo '$','$','$'"
    sSQL = VBsprintf(sSQL, txtBanco_Cod.Text, txtCuenta_Cod.Text, vRegistro)
    ExecuteSQL cCONNECT, sSQL
    
    MsgBox "Proceso Culminado Correctamente..", vbInformation, Me.Caption
    
    Call Mostrar_Datos
        
    Exit Sub
Mensaje:
    MsgBox err.Description, vbCritical, Me.Caption
End Sub
Private Sub Cargar_Archivo_BIF()
    On Error GoTo Mensaje
    Dim rs As New ADODB.Recordset
    Dim Monto_Total As Double
    Dim Total_Registros As Integer
    Dim sSQL As String
    
    Dim aCampos(2) As Variant
    Dim aValores(2) As Variant

    aCampos(0) = "FECHA"
    aCampos(1) = "DESCIPCION"
    aCampos(2) = "MONTO"

    With rs
        .CursorType = adOpenDynamic
        With .Fields
            .Append "FECHA", adVarChar, 1000, adFldIsNullable
            .Append "DESCIPCION", adVarChar, 100, adFldIsNullable
            .Append "MONTO", adVarChar, 50, adFldIsNullable
        End With
        .Open
    End With

    Dim ARCHIVO As String
    CommonDialog1.DialogTitle = "Seleccione un archivo excel - BIF"
    CommonDialog1.Filter = "Archivo excel|*.xlsx|Archivo excel 97-2003|*.xls|Archivo CSV|*.csv"
    
    'dialogBuscar.InitDir = ruta
    CommonDialog1.FileName = ""
    CommonDialog1.CancelError = False
    CommonDialog1.ShowOpen
    ARCHIVO = CommonDialog1.FileName
    
    If ARCHIVO = "" Then
        MsgBox "Ningun Archivo Seleccionado", vbInformation, "Mensaje del Sistema"
        Exit Sub
    End If
    Dim oExcel As Object
    Dim oWorkbooks As Object
    Set oExcel = CreateObject("Excel.Application")
    Set oWorkbooks = oExcel.Workbooks.Add()
   
    oExcel.Application.Workbooks.Open FileName:=ARCHIVO
    Total_Registros = 0: Monto_Total = 0
    Fila_Inicial = 0
    Fila_Final = 0
    For X = 1 To 500
        If Len(Trim(oExcel.ActiveSheet.Range("A" & X))) > 0 And Len(Trim(oExcel.ActiveSheet.Range("B" & X))) > 0 And Len(Trim(oExcel.ActiveSheet.Range("D" & X))) > 0 Then
           Fila_Final = X
           If Fila_Inicial = 0 Then Fila_Inicial = X
        End If
    Next
    'Replace("- 0.40", " ", "")
    If Fila_Final > 0 Then
        For X = Fila_Inicial + 1 To Fila_Final
            If Len(Trim(oExcel.ActiveSheet.Range("A" & X))) > 0 And Len(Trim(oExcel.ActiveSheet.Range("B" & X))) > 0 And Left(UCase(Trim(oExcel.ActiveSheet.Range("D" & X))), 6) <> "DEBITO" Then
                aValores(0) = Format(oExcel.ActiveSheet.Range("B" & X), "DD/MM/YYYY")
                
                If Right(Trim(oExcel.ActiveSheet.Range("A" & X)), 3) = "ITF" Then
                    aValores(1) = Right(Trim(oExcel.ActiveSheet.Range("A" & X)), 3)
                Else
                    aValores(1) = Left(Trim(oExcel.ActiveSheet.Range("A" & X)), 3)
                End If
                
                aValores(2) = Format(CDbl(Trim(oExcel.ActiveSheet.Range("D" & X))) * -1, "#####0.00")
                
                Total_Registros = Total_Registros + 1
                 
                rs.AddNew aCampos, aValores
                rs.Update
            End If
        Next
    End If
    
    Set grxDatos.ADORecordset = rs
    oExcel.DisplayAlerts = False
    oExcel.ActiveWorkbook.Close
    oExcel.Quit
    Set oExcel = Nothing
    
    Dim vRegistro As String
    
    grxDatos.MoveFirst
    For I = 1 To Total_Registros '--grxDatos.RowCount
        If Len(grxDatos.Value(grxDatos.Columns("FECHA").Index)) = 10 And (grxDatos.Value(grxDatos.Columns("MONTO").Index)) > 0 Then
           vRegistro = vRegistro & grxDatos.Value(grxDatos.Columns("FECHA").Index) & "-" & grxDatos.Value(grxDatos.Columns("DESCIPCION").Index) & "-" & grxDatos.Value(grxDatos.Columns("MONTO").Index) & "|"
        End If
        grxDatos.MoveNext
    Next
    grxDatos.MoveFirst
    
    sSQL = "exec Fi_Genera_Movimiento_Bancario_Data_Banco_Masivo '$','$','$'"
    sSQL = VBsprintf(sSQL, txtBanco_Cod.Text, txtCuenta_Cod.Text, vRegistro)
    ExecuteSQL cCONNECT, sSQL
    
    MsgBox "Proceso Culminado Correctamente..", vbInformation, Me.Caption
    
    Call Mostrar_Datos
        
    Exit Sub
Mensaje:
    MsgBox err.Description, vbCritical, Me.Caption
End Sub
Private Sub Cargar_Archivo_FINANCIERO()
    On Error GoTo Mensaje
    Dim rs As New ADODB.Recordset
    Dim Monto_Total As Double
    Dim Total_Registros As Integer
    Dim sSQL As String
    
    Dim aCampos(2) As Variant
    Dim aValores(2) As Variant

    aCampos(0) = "FECHA"
    aCampos(1) = "DESCIPCION"
    aCampos(2) = "MONTO"

    With rs
        .CursorType = adOpenDynamic
        With .Fields
            .Append "FECHA", adVarChar, 1000, adFldIsNullable
            .Append "DESCIPCION", adVarChar, 100, adFldIsNullable
            .Append "MONTO", adVarChar, 50, adFldIsNullable
        End With
        .Open
    End With

    Dim ARCHIVO As String
    CommonDialog1.DialogTitle = "Seleccione un archivo excel - FINANCIERO"
    CommonDialog1.Filter = "Archivo excel|*.xlsx|Archivo excel 97-2003|*.xls"
    
    'dialogBuscar.InitDir = ruta
    CommonDialog1.FileName = ""
    CommonDialog1.CancelError = False
    CommonDialog1.ShowOpen
    ARCHIVO = CommonDialog1.FileName
    
    If ARCHIVO = "" Then
        MsgBox "Ningun Archivo Seleccionado", vbInformation, "Mensaje del Sistema"
        Exit Sub
    End If
    Dim oExcel As Object
    Dim oWorkbooks As Object
    Set oExcel = CreateObject("Excel.Application")
    Set oWorkbooks = oExcel.Workbooks.Add()
   
    oExcel.Application.Workbooks.Open FileName:=ARCHIVO
    Total_Registros = 0: Monto_Total = 0
    Fila_Inicial = 0
    Fila_Final = 0
    For X = 1 To 500
        If Len(Trim(oExcel.ActiveSheet.Range("B" & X))) > 0 And Len(Trim(oExcel.ActiveSheet.Range("F" & X))) > 0 And Len(Trim(oExcel.ActiveSheet.Range("K" & X))) > 0 Then
           Fila_Final = X
           If Fila_Inicial = 0 Then Fila_Inicial = X
        End If
    Next
    'Replace("- 0.40", " ", "")
    If Fila_Final > 0 Then
        For X = Fila_Inicial + 1 To Fila_Final
            If Len(Trim(oExcel.ActiveSheet.Range("B" & X))) > 0 And Len(Trim(oExcel.ActiveSheet.Range("F" & X))) > 0 And Left(UCase(Trim(oExcel.ActiveSheet.Range("K" & X))), 5) <> "MONTO" Then
               aValores(0) = Format(oExcel.ActiveSheet.Range("B" & X), "DD/MM/YYYY")
               aValores(1) = Left(Trim(oExcel.ActiveSheet.Range("F" & X)), 3)
               aValores(2) = Format(CDbl(Replace(Trim(oExcel.ActiveSheet.Range("K" & X)), " ", "")) * -1, "#####0.00")
               Total_Registros = Total_Registros + 1
                
               rs.AddNew aCampos, aValores
               rs.Update
            End If
        Next
    End If
    
    Set grxDatos.ADORecordset = rs
    oExcel.DisplayAlerts = False
    oExcel.ActiveWorkbook.Close
    oExcel.Quit
    Set oExcel = Nothing
    
    Dim vRegistro As String
    
    grxDatos.MoveFirst
    For I = 1 To Total_Registros '--grxDatos.RowCount
        If Len(grxDatos.Value(grxDatos.Columns("FECHA").Index)) = 10 And (grxDatos.Value(grxDatos.Columns("MONTO").Index)) > 0 Then
           vRegistro = vRegistro & grxDatos.Value(grxDatos.Columns("FECHA").Index) & "-" & grxDatos.Value(grxDatos.Columns("DESCIPCION").Index) & "-" & grxDatos.Value(grxDatos.Columns("MONTO").Index) & "|"
        End If
        grxDatos.MoveNext
    Next
    grxDatos.MoveFirst
    
    sSQL = "exec Fi_Genera_Movimiento_Bancario_Data_Banco_Masivo '$','$','$'"
    sSQL = VBsprintf(sSQL, txtBanco_Cod.Text, txtCuenta_Cod.Text, vRegistro)
    ExecuteSQL cCONNECT, sSQL
    
    MsgBox "Proceso Culminado Correctamente..", vbInformation, Me.Caption
    
    Call Mostrar_Datos
        
    Exit Sub
Mensaje:
    MsgBox err.Description, vbCritical, Me.Caption
End Sub

