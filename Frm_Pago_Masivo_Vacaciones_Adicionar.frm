VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.ocx"
Begin VB.Form Frm_Pago_Masivo_Vacaciones_Adicionar 
   Caption         =   "Adicionar Mov. Bancario - Vacaciones"
   ClientHeight    =   8070
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   13425
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   8070
   ScaleWidth      =   13425
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox Txt_Mes 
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
      Left            =   11880
      MaxLength       =   2
      TabIndex        =   28
      Top             =   7560
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.TextBox Txt_Ano 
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
      Left            =   11040
      MaxLength       =   4
      TabIndex        =   27
      Top             =   7560
      Visible         =   0   'False
      Width           =   705
   End
   Begin VB.TextBox TxtImporte_Banco 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1920
      Locked          =   -1  'True
      TabIndex        =   24
      Text            =   "0.00"
      Top             =   7650
      Width           =   1215
   End
   Begin VB.TextBox TxtImporte_Planilla 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1920
      Locked          =   -1  'True
      TabIndex        =   21
      Text            =   "0.00"
      Top             =   7260
      Width           =   1215
   End
   Begin VB.TextBox Txtcod_Fabrica 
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
      Left            =   9600
      MaxLength       =   3
      TabIndex        =   20
      Top             =   7560
      Visible         =   0   'False
      Width           =   705
   End
   Begin VB.TextBox Txt_Tipo 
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
      Left            =   10440
      TabIndex        =   19
      Top             =   7560
      Visible         =   0   'False
      Width           =   495
   End
   Begin GridEX20.GridEX grxDatos 
      Height          =   1545
      Left            =   4440
      TabIndex        =   18
      Top             =   4440
      Visible         =   0   'False
      Width           =   8445
      _ExtentX        =   14896
      _ExtentY        =   2725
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
      Column(1)       =   "Frm_Pago_Masivo_Vacaciones_Adicionar.frx":0000
      Column(2)       =   "Frm_Pago_Masivo_Vacaciones_Adicionar.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "Frm_Pago_Masivo_Vacaciones_Adicionar.frx":016C
      FormatStyle(2)  =   "Frm_Pago_Masivo_Vacaciones_Adicionar.frx":02A4
      FormatStyle(3)  =   "Frm_Pago_Masivo_Vacaciones_Adicionar.frx":0354
      FormatStyle(4)  =   "Frm_Pago_Masivo_Vacaciones_Adicionar.frx":0408
      FormatStyle(5)  =   "Frm_Pago_Masivo_Vacaciones_Adicionar.frx":04E0
      FormatStyle(6)  =   "Frm_Pago_Masivo_Vacaciones_Adicionar.frx":0598
      ImageCount      =   0
      PrinterProperties=   "Frm_Pago_Masivo_Vacaciones_Adicionar.frx":0678
   End
   Begin VB.Frame Frame3 
      Appearance      =   0  'Flat
      Caption         =   " Datos Planilla de Haberes "
      ForeColor       =   &H80000008&
      Height          =   840
      Left            =   30
      TabIndex        =   12
      Top             =   1080
      Width           =   13335
      Begin VB.TextBox Txt_Total_Registros 
         Alignment       =   2  'Center
         Enabled         =   0   'False
         Height          =   285
         Left            =   10680
         Locked          =   -1  'True
         TabIndex        =   25
         Top             =   360
         Width           =   495
      End
      Begin VB.TextBox Txt_Num_Planilla 
         Alignment       =   2  'Center
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1620
         MaxLength       =   8
         TabIndex        =   4
         Top             =   360
         Width           =   1110
      End
      Begin VB.CommandButton CmdCargar 
         BackColor       =   &H00C0C0C0&
         Caption         =   "&Cargar Planilla Haberes"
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
         Left            =   11760
         Style           =   1  'Graphical
         TabIndex        =   13
         Top             =   180
         Width           =   1455
      End
      Begin VB.TextBox Txt_Monto_Planilla 
         Alignment       =   1  'Right Justify
         Enabled         =   0   'False
         Height          =   285
         Left            =   7920
         Locked          =   -1  'True
         TabIndex        =   6
         Text            =   "0.00"
         Top             =   360
         Width           =   975
      End
      Begin MSComCtl2.DTPicker DpFec_Transaccion 
         Height          =   315
         Left            =   4560
         TabIndex        =   5
         Top             =   360
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   556
         _Version        =   393216
         Format          =   118685697
         CurrentDate     =   37543
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Total Registros :"
         Height          =   195
         Index           =   5
         Left            =   9345
         TabIndex        =   26
         Top             =   375
         Width           =   1155
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Planilla Nro. :"
         Height          =   195
         Index           =   6
         Left            =   240
         TabIndex        =   16
         Top             =   370
         Width           =   930
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Fecha Operación:"
         Height          =   195
         Index           =   7
         Left            =   3120
         TabIndex        =   15
         Top             =   375
         Width           =   1275
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Monto Total Planilla :"
         Height          =   195
         Index           =   4
         Left            =   6240
         TabIndex        =   14
         Top             =   375
         Width           =   1485
      End
   End
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   5055
      Left            =   30
      TabIndex        =   8
      Top             =   2040
      Width           =   13335
      Begin GridEX20.GridEX GridEX1 
         Height          =   4575
         Left            =   120
         TabIndex        =   9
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
         Column(1)       =   "Frm_Pago_Masivo_Vacaciones_Adicionar.frx":0850
         Column(2)       =   "Frm_Pago_Masivo_Vacaciones_Adicionar.frx":0918
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_Pago_Masivo_Vacaciones_Adicionar.frx":09BC
         FormatStyle(2)  =   "Frm_Pago_Masivo_Vacaciones_Adicionar.frx":0AF4
         FormatStyle(3)  =   "Frm_Pago_Masivo_Vacaciones_Adicionar.frx":0BA4
         FormatStyle(4)  =   "Frm_Pago_Masivo_Vacaciones_Adicionar.frx":0C58
         FormatStyle(5)  =   "Frm_Pago_Masivo_Vacaciones_Adicionar.frx":0D30
         FormatStyle(6)  =   "Frm_Pago_Masivo_Vacaciones_Adicionar.frx":0DE8
         ImageCount      =   0
         PrinterProperties=   "Frm_Pago_Masivo_Vacaciones_Adicionar.frx":0EC8
      End
   End
   Begin VB.Frame Frame2 
      Appearance      =   0  'Flat
      Caption         =   " Datos del Movimiento Bancario "
      ForeColor       =   &H80000008&
      Height          =   840
      Left            =   30
      TabIndex        =   7
      Top             =   140
      Width           =   13335
      Begin VB.TextBox txtBanco_Des 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1785
         MaxLength       =   30
         TabIndex        =   1
         Top             =   360
         Width           =   4695
      End
      Begin VB.TextBox txtBanco_Cod 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   945
         MaxLength       =   3
         TabIndex        =   0
         Top             =   360
         Width           =   720
      End
      Begin VB.TextBox txtCuenta_Des 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   9345
         MaxLength       =   30
         TabIndex        =   3
         Top             =   360
         Width           =   3855
      End
      Begin VB.TextBox txtCuenta_Cod 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   8520
         MaxLength       =   3
         TabIndex        =   2
         Top             =   360
         Width           =   720
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Banco :"
         Height          =   195
         Index           =   1
         Left            =   240
         TabIndex        =   11
         Top             =   370
         Width           =   555
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Cuenta :"
         Height          =   195
         Index           =   0
         Left            =   7680
         TabIndex        =   10
         Top             =   375
         Width           =   600
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   630
      Left            =   5640
      TabIndex        =   17
      Top             =   7320
      Width           =   2820
      _ExtentX        =   4974
      _ExtentY        =   1111
      Custom          =   $"Frm_Pago_Masivo_Vacaciones_Adicionar.frx":10A0
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1350
      ControlHeigth   =   600
      ControlSeparator=   70
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   8760
      Top             =   7560
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      Caption         =   "Importe Total Banco :"
      Height          =   195
      Index           =   3
      Left            =   120
      TabIndex        =   23
      Top             =   7680
      Width           =   1530
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      Caption         =   "Importe Total Planilla :"
      Height          =   195
      Index           =   2
      Left            =   120
      TabIndex        =   22
      Top             =   7320
      Width           =   1560
   End
End
Attribute VB_Name = "Frm_Pago_Masivo_Vacaciones_Adicionar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo As String
Public Descripcion As String
Public TipoAdd As String
Public sTipo As String
Dim strSQL As String

Private Sub Mostrar_Datos()
Dim strSQL As String
Dim Importe_Planilla As Double
Dim Importe_Banco As Double
Dim Num_Registros As Integer
Dim Clave As String
On Error GoTo Fin
    strSQL = "EXEC FI_Muestra_Pago_Masivo_Vacaciones_Pendientes '" & Txtcod_Fabrica & "','" & Txt_Tipo & "','" & Txt_Ano & "','" & Txt_Mes & "'"
    
    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
   
    Call Formato_Grilla
 
    GridEX1.MoveFirst: Num_Registros = 0: Importe_Planilla = 0: Importe_Banco = 0
    For I = 1 To 500
        If Clave <> Trim(GridEX1.Value(GridEX1.Columns("CODIGO").Index)) & Trim(GridEX1.Value(GridEX1.Columns("DESCRIPCION").Index)) & CStr(Trim(GridEX1.Value(GridEX1.Columns("MONTO_BANCO").Index))) Then
           Clave = Trim(GridEX1.Value(GridEX1.Columns("CODIGO").Index)) & Trim(GridEX1.Value(GridEX1.Columns("DESCRIPCION").Index)) & CStr(Trim(GridEX1.Value(GridEX1.Columns("MONTO_BANCO").Index)))
           Importe_Planilla = Importe_Planilla + CDbl(GridEX1.Value(GridEX1.Columns("Monto_Planilla").Index))
           Importe_Banco = Importe_Banco + CDbl(GridEX1.Value(GridEX1.Columns("Monto_Banco").Index))
        End If
        GridEX1.MoveNext
    Next
    GridEX1.MoveFirst
    
    TxtImporte_Planilla.Text = Format(Importe_Planilla, "#,##0.00")
    TxtImporte_Banco.Text = Format(Importe_Banco, "#,##0.00")

    Txt_Monto_Planilla.BackColor = &H80000005
    TxtImporte_Banco.BackColor = &H80000005
    TxtImporte_Planilla.BackColor = &H80000005
    
    If CDbl(Txt_Monto_Planilla.Text) <> CDbl(TxtImporte_Banco.Text) Then
       Txt_Monto_Planilla.BackColor = &HFF&
       TxtImporte_Banco.BackColor = &HFF&
    End If
    
    If CDbl(TxtImporte_Planilla.Text) <> CDbl(TxtImporte_Banco.Text) And TxtImporte_Banco.BackColor = &H80000005 Then
       If (CDbl(TxtImporte_Planilla.Text) - CDbl(TxtImporte_Banco.Text)) > 0.1 Then
          TxtImporte_Planilla.BackColor = &HC000&
          TxtImporte_Banco.BackColor = &HC000&
       ElseIf (CDbl(TxtImporte_Planilla.Text) - CDbl(TxtImporte_Banco.Text)) < -0.1 Then
          TxtImporte_Planilla.BackColor = &HC000&
          TxtImporte_Banco.BackColor = &HC000&
       End If
    End If
    
Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub
Private Sub Formato_Grilla()
With GridEX1
    .Columns("Cod_Fabrica").Width = 0
    .Columns("Tip_Planilla").Width = 0
    .Columns("Num_Corre_Planilla").Width = 0
    .Columns("Periodo").Width = 0
    .Columns("Nro_DocIde").Width = 0
    .Columns("Num_Transaccion").Width = 0
    .Columns("Cod_TipAnEX").Width = 0
    .Columns("Cod_Anxo").Width = 0

    .Columns("Codigo").Width = 700
    .Columns("Codigo").Caption = "Codigo"
    .Columns("Codigo").HeaderAlignment = jgexAlignCenter
    .Columns("Codigo").TextAlignment = jgexAlignCenter
    
    .Columns("Trabajador").Width = 3400
    .Columns("Trabajador").Caption = "Trabajador"
    .Columns("Trabajador").HeaderAlignment = jgexAlignCenter
    .Columns("Trabajador").TextAlignment = jgexAlignLeft

    .Columns("Monto_Planilla").Width = 1300
    .Columns("Monto_Planilla").Caption = "Importe Planilla"
    .Columns("Monto_Planilla").HeaderAlignment = jgexAlignCenter
    .Columns("Monto_Planilla").TextAlignment = jgexAlignRight
    .Columns("Monto_Planilla").Format = "#,##0.00"
    
    .Columns("Monto_Banco").Width = 1300
    .Columns("Monto_Banco").Caption = "Importe Banco"
    .Columns("Monto_Banco").HeaderAlignment = jgexAlignCenter
    .Columns("Monto_Banco").TextAlignment = jgexAlignRight
    .Columns("Monto_Banco").Format = "#,##0.00"

    .Columns("Fec_Inicio_Vacaciones").Width = 1400
    .Columns("Fec_Inicio_Vacaciones").Caption = "Inicio Vacaciones"
    .Columns("Fec_Inicio_Vacaciones").HeaderAlignment = jgexAlignCenter
    .Columns("Fec_Inicio_Vacaciones").TextAlignment = jgexAlignCenter

    .Columns("Fec_Fin_Vacaciones").Width = 1400
    .Columns("Fec_Fin_Vacaciones").Caption = "Final Vacaciones"
    .Columns("Fec_Fin_Vacaciones").HeaderAlignment = jgexAlignCenter
    .Columns("Fec_Fin_Vacaciones").TextAlignment = jgexAlignCenter

    .Columns("Dias").Width = 600
    .Columns("Dias").Caption = "Dias"
    .Columns("Dias").HeaderAlignment = jgexAlignCenter
    .Columns("Dias").TextAlignment = jgexAlignCenter
    .Columns("Dias").Format = "#,##0"
            
    .Columns("Descripcion").Width = 2930
    .Columns("Descripcion").Caption = "Glosa"
    .Columns("Descripcion").HeaderAlignment = jgexAlignCenter
    .Columns("Descripcion").TextAlignment = jgexAlignLeft
End With
End Sub

Private Sub CmdCargar_Click()
    Call Cargar_Archivo
End Sub
Private Sub Cargar_Archivo()
    On Error GoTo Mensaje
    Dim rs As New ADODB.Recordset
    Dim Monto_Total As Double
    Dim Total_Registros As Integer
    
    Dim aCampos(2) As Variant
    Dim aValores(2) As Variant

    aCampos(0) = "TRABAJADOR"
    aCampos(1) = "DNI"
    aCampos(2) = "MONTO"

    With rs
        .CursorType = adOpenDynamic
        With .Fields
            .Append "TRABAJADOR", adVarChar, 1000, adFldIsNullable
            .Append "DNI", adVarChar, 15, adFldIsNullable
            .Append "MONTO", adVarChar, 50, adFldIsNullable
        End With
        .Open
    End With

    Dim ARCHIVO As String
    CommonDialog1.DialogTitle = "Seleccione un archivo excel"
    CommonDialog1.Filter = "Archivo excel|*.xls|Archivo excel binario|*.xlsb"
    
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
    For X = 1 To 1000
        If Len(Trim(oExcel.ActiveSheet.Range("G" & X))) > 0 Then
           Fila_Final = X
           If Fila_Inicial = 0 Then Fila_Inicial = X
        End If
    Next
    
    If (InStr(1, ARCHIVO, "BCP")) > 0 Then
        For X = Fila_Inicial + 1 To Fila_Final
            If Len(Trim(oExcel.ActiveSheet.Range("A" & X))) > 0 Then
                If UCase(Trim(oExcel.ActiveSheet.Range("L" & X))) = "PROCESADA" Then
                   aValores(0) = oExcel.ActiveSheet.Range("B" & X)
                   aValores(1) = Right(Trim(oExcel.ActiveSheet.Range("C" & X)), 8)
                   aValores(2) = mid(oExcel.ActiveSheet.Range("G" & X), 4, 50)
                   Total_Registros = Total_Registros + 1
                   Monto_Total = Monto_Total + CDbl(aValores(2))
                   rs.AddNew aCampos, aValores
                   rs.Update
                Else
                   MsgBox "ERROR EN EL ESTADO"
                End If
            End If
        Next
    Else
'        Txt_Num_Planilla.Text = Trim(oExcel.ActiveSheet.Range("B22"))
'        DpFec_Transaccion.Value = Trim(Left(oExcel.ActiveSheet.Range("B23"), 10))
        
        If (InStr(1, txtBanco_Des.Text, "INTERBANK")) > 0 Then
            For X = 1 To 1000
                If Len(Trim(oExcel.ActiveSheet.Range("Q" & X))) > 0 Then
                   Fila_Final = X
                   If Fila_Inicial = 0 Then Fila_Inicial = X
                End If
            Next
    
           For X = Fila_Inicial To Fila_Final
                If Len(Trim(oExcel.ActiveSheet.Range("B" & X))) > 0 Then
                    Dim cadena As String
                    cadena = InStrRev(oExcel.ActiveSheet.Range("B" & X), "DNI")
                    aValores(0) = oExcel.ActiveSheet.Range("B" & X)
                    aValores(1) = Right(Trim(oExcel.ActiveSheet.Range("B" & X)), 8)
                    aValores(2) = Trim(oExcel.ActiveSheet.Range("Q" & X))
                    Total_Registros = Total_Registros + 1
                    Monto_Total = Monto_Total + CDbl(aValores(2))
                    rs.AddNew aCampos, aValores
                    rs.Update
                End If
            Next
        Else
            For X = Fila_Inicial + 1 To Fila_Final
                If Len(Trim(oExcel.ActiveSheet.Range("G" & X))) > 0 Then
                    aValores(0) = oExcel.ActiveSheet.Range("E" & X)
                    aValores(1) = Right(Trim(oExcel.ActiveSheet.Range("G" & X)), 8)
                    aValores(2) = Trim(oExcel.ActiveSheet.Range("H" & X))
                    Total_Registros = Total_Registros + 1
                    Monto_Total = Monto_Total + CDbl(aValores(2))
                    rs.AddNew aCampos, aValores
                    rs.Update
                End If
            Next
        End If
    End If
    Txt_Total_Registros.Text = Format(Total_Registros, "#,##0")
    Txt_Monto_Planilla.Text = Format(Monto_Total, "#,##0.00")
    
    Set grxDatos.ADORecordset = rs
    oExcel.DisplayAlerts = False
    oExcel.ActiveWorkbook.Close
    oExcel.Quit
    Set oExcel = Nothing
    
    Call ExecuteSQL(cCONNECT, "DELETE FI_Temporal_Pago_Masivo_Vacaciones")
    grxDatos.MoveFirst
    For I = 1 To Total_Registros '--grxDatos.RowCount
        If Trim(grxDatos.Value(grxDatos.Columns("TRABAJADOR").Index)) <> "" Then
           Call ExecuteSQL(cCONNECT, "INSERT FI_Temporal_Pago_Masivo_Vacaciones (Nro_DocIde,Monto,Cod_Anxo) values('" & grxDatos.Value(grxDatos.Columns("Dni").Index) & "'," & CDbl(grxDatos.Value(grxDatos.Columns("Monto").Index)) & ",'')")
        End If
        grxDatos.MoveNext
    Next
    grxDatos.MoveFirst

    Call Mostrar_Datos
        
    Exit Sub
Mensaje:
    MsgBox err.Description, vbCritical, Me.Caption
End Sub

Private Sub Form_Load()
    DpFec_Transaccion.Value = Date
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
    Case "GUARDAR"
    
        If GridEX1.RowCount = 0 Then Exit Sub
        If Len(txtBanco_Cod) = 0 Or Len(txtCuenta_Cod) = 0 Then Exit Sub
        If (InStr(1, txtBanco_Des.Text, "INTERBANK")) > 0 Then Txt_Num_Planilla = CStr(DpFec_Transaccion.Value)
        If Len(Txt_Num_Planilla) <> 8 Or CDbl(Txt_Monto_Planilla) = 0 Or Len(Txt_Total_Registros) = 0 Then MsgBox "Falta completar los datos..", vbInformation, Me.Caption:   Exit Sub
        'If CInt(Txt_Total_Registros) = 0 Then MsgBox "Importe la Planilla de Haberes..", vbInformation, Me.Caption:  Exit Sub
        'If Txt_Monto_Planilla.BackColor <> &H80000005 Then MsgBox "Verifique los importes..", vbInformation, Me.Caption: Exit Sub
        'If CDbl(Txt_Monto_Planilla.Text) <> CDbl(TxtImporte_Banco.Text) Then MsgBox "Verifique los importes..", vbInformation, Me.Caption: Exit Sub
        
        If MsgBox("Esta usted seguro de Generar el Movimiento Bancario..", vbQuestion + vbYesNo, Me.Caption) = vbNo Then Exit Sub
        If TxtImporte_Planilla.BackColor <> &H80000005 Then
            If MsgBox("El Importe Calculado en la Planilla No Cuadra con el Importe Depositado" & vbCrLf & "Desea continuar con el proceso..", vbQuestion + vbYesNo, Me.Caption) = vbNo Then
                Exit Sub
            End If
        End If
        Call Generar_Movimiento
    
    Case "CANCELAR"
         Unload Me

    End Select
End Sub

Private Sub Txt_Num_Planilla_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 And Len(Txt_Num_Planilla) > 0 Then
       SendKeys "{TAB}"
    Else
       SoloNumeros Txt_Num_Planilla, KeyAscii, False, 0, 8
    End If
End Sub
Private Sub Txt_Num_Planilla_LostFocus()
    Txt_Num_Planilla = Format(Txt_Num_Planilla, "00000000")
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
  If KeyAscii = 13 Then Call Busca_Opcion_Cuenta("Sec_Cuenta_Banco", "cod_cuenta", "Tg_Bancos_Cuentas where Cod_Banco ='" & txtBanco_Cod & "' and ", txtCuenta_Cod, txtCuenta_Des, 2, Me)
End Sub


Private Sub Generar_Movimiento()
On Error GoTo errx
Dim sSQL As String
Dim NumPlanilla As String

If (InStr(1, txtBanco_Des.Text, "INTERBANK")) > 0 Then NumPlanilla = CStr(DpFec_Transaccion.Value) Else NumPlanilla = Txt_Num_Planilla.Text

GridEX1.Row = 1
For I = 1 To Me.GridEX1.RowCount
    If GridEX1.Value(GridEX1.Columns("CODIGO").Index) <> 0 Then
        sSQL = "Fi_Genera_Mov_Pago_Masivo_Vacaciones '$','$','$','$','$',$,'$','$','$',$"
        sSQL = VBsprintf(sSQL, txtBanco_Cod.Text, txtCuenta_Cod.Text, DpFec_Transaccion.Value, GridEX1.Value(GridEX1.Columns("Cod_TipAnex").Index), GridEX1.Value(GridEX1.Columns("Cod_Anxo").Index), GridEX1.Value(GridEX1.Columns("Monto_Banco").Index), NumPlanilla, GridEX1.Value(GridEX1.Columns("Descripcion").Index), vusu, GridEX1.Value(GridEX1.Columns("Num_Corre_Planilla").Index))
        ExecuteSQL cCONNECT, sSQL
    End If
    GridEX1.MoveNext
Next

Mensaje kMESSAGE_INF_PROCESS_SATISFACTO
Unload Me

Exit Sub
errx:
    errores err.Number
End Sub
