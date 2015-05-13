VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form Frm_Pago_Masivo_Vacaciones 
   Caption         =   "Generar Mov. Bancario - Vacaciones"
   ClientHeight    =   8250
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   15585
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   8250
   ScaleWidth      =   15585
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   6375
      Left            =   30
      TabIndex        =   12
      Top             =   800
      Width           =   15500
      Begin GridEX20.GridEX GridEX1 
         Height          =   6015
         Left            =   120
         TabIndex        =   13
         Top             =   240
         Width           =   15255
         _ExtentX        =   26908
         _ExtentY        =   10610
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
         Column(1)       =   "Frm_Pago_Masivo_Vacaciones.frx":0000
         Column(2)       =   "Frm_Pago_Masivo_Vacaciones.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_Pago_Masivo_Vacaciones.frx":016C
         FormatStyle(2)  =   "Frm_Pago_Masivo_Vacaciones.frx":02A4
         FormatStyle(3)  =   "Frm_Pago_Masivo_Vacaciones.frx":0354
         FormatStyle(4)  =   "Frm_Pago_Masivo_Vacaciones.frx":0408
         FormatStyle(5)  =   "Frm_Pago_Masivo_Vacaciones.frx":04E0
         FormatStyle(6)  =   "Frm_Pago_Masivo_Vacaciones.frx":0598
         ImageCount      =   0
         PrinterProperties=   "Frm_Pago_Masivo_Vacaciones.frx":0678
      End
   End
   Begin VB.Frame Frame2 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   855
      Left            =   30
      TabIndex        =   2
      Top             =   -60
      Width           =   15500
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
         Left            =   13920
         Picture         =   "Frm_Pago_Masivo_Vacaciones.frx":0850
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   180
         Width           =   1450
      End
      Begin VB.TextBox Txt_Planilla 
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
         Left            =   4410
         TabIndex        =   5
         Top             =   420
         Width           =   2175
      End
      Begin VB.TextBox Txt_Tipo 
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
         Left            =   3900
         MaxLength       =   1
         TabIndex        =   4
         Top             =   420
         Width           =   495
      End
      Begin VB.TextBox TxtNom_Fabrica 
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
         Left            =   855
         TabIndex        =   3
         Top             =   420
         Width           =   2865
      End
      Begin VB.TextBox Txtcod_Fabrica 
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
         Left            =   120
         MaxLength       =   3
         TabIndex        =   0
         Top             =   420
         Width           =   705
      End
      Begin MSComCtl2.DTPicker dtpAnoMes 
         Height          =   285
         Left            =   6675
         TabIndex        =   7
         Top             =   435
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   503
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CustomFormat    =   "MMM yyyy"
         Format          =   90832899
         CurrentDate     =   37887
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "TIPO DE PLANILLA"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   180
         Left            =   3870
         TabIndex        =   10
         Top             =   240
         Width           =   1470
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "FABRICA"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   180
         Left            =   150
         TabIndex        =   9
         Top             =   240
         Width           =   705
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "AÑO-MES"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   180
         Left            =   6690
         TabIndex        =   8
         Top             =   240
         Width           =   705
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt5 
      Height          =   630
      Left            =   720
      TabIndex        =   1
      Top             =   9720
      Width           =   1395
      _ExtentX        =   2461
      _ExtentY        =   1111
      Custom          =   "0~0~CARGAINCFIJO~Verdadero~Verdadero~&Carga Incentivos Fijos~0~0~1~~0~Falso~Falso~&Carga Incentivos Fijos~"
      Orientacion     =   0
      Style           =   0
      Language        =   1
      TypeImageList   =   0
      ControlWidth    =   1350
      ControlHeigth   =   600
      ControlSeparator=   70
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   630
      Left            =   5760
      TabIndex        =   11
      Top             =   7440
      Width           =   4230
      _ExtentX        =   7461
      _ExtentY        =   1111
      Custom          =   $"Frm_Pago_Masivo_Vacaciones.frx":0952
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1350
      ControlHeigth   =   600
      ControlSeparator=   70
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   360
      Top             =   7560
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_Pago_Masivo_Vacaciones"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo As String
Public Descripcion As String
Public sTipo As String
Public Saccion As String
Public Snum_corre_planilla As String
Public SANO As String
Public SMES As String
Dim strSQL As String
Public Vok As Boolean
Public scod_fabrica As String
Public SanoSemana As String
Public TipoAdd As String
Public Flg_VacPagParc As String
Public simporte_vacaciones As Double
Public strSQL1 As String
Public RsVacaciones As New ADODB.Recordset
Public modo As String







Private Sub cmdBuscar_Click()
    Call Mostrar_Datos
End Sub
Private Sub Mostrar_Datos()
Dim strSQL As String
On Error GoTo Fin
    strSQL = "EXEC FI_Muestra_Pago_Masivo_Vacaciones '" & Txtcod_Fabrica & "','" & Txt_Tipo & "','" & Format(dtpAnoMes, "yyyy") & "','" & Format(dtpAnoMes, "mm") & "'"
    
    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    Call Formato_Grilla
    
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
    .Columns("Cod_Afp").Width = 0
    .Columns("Glosa").Width = 0
    .Columns("Nro_DocIde").Width = 0
    .Columns("Num_Transaccion").Width = 0
    .Columns("Cod_TipAnEX").Width = 0
    .Columns("Cod_Anxo").Width = 0
    
    .Columns("Codigo").Width = 700
    .Columns("Codigo").Caption = "Codigo"
    .Columns("Codigo").HeaderAlignment = jgexAlignCenter
    .Columns("Codigo").TextAlignment = jgexAlignCenter

    .Columns("Trabajador").Width = 3160
    .Columns("Trabajador").Caption = "Trabajador"
    .Columns("Trabajador").HeaderAlignment = jgexAlignCenter
    .Columns("Trabajador").TextAlignment = jgexAlignLeft

    .Columns("Importe").Width = 900
    .Columns("Importe").Caption = "Importe"
    .Columns("Importe").HeaderAlignment = jgexAlignCenter
    .Columns("Importe").TextAlignment = jgexAlignRight
    .Columns("Neto").Format = "#,##0.00"

    .Columns("Neto").Width = 900
    .Columns("Neto").Caption = "Neto"
    .Columns("Neto").HeaderAlignment = jgexAlignCenter
    .Columns("Neto").TextAlignment = jgexAlignRight
    .Columns("Neto").Format = "#,##0.00"

    .Columns("Ingreso").Width = 1100
    .Columns("Ingreso").Caption = "Fec Ingreso"
    .Columns("Ingreso").HeaderAlignment = jgexAlignCenter
    .Columns("Ingreso").TextAlignment = jgexAlignCenter

    .Columns("Fec_Cese").Width = 1100
    .Columns("Fec_Cese").Caption = "Fec Cese"
    .Columns("Fec_Cese").HeaderAlignment = jgexAlignCenter
    .Columns("Fec_Cese").TextAlignment = jgexAlignCenter

    .Columns("Fec_Inicio_Vacaciones").Width = 1200
    .Columns("Fec_Inicio_Vacaciones").Caption = "Inicio Vacaciones"
    .Columns("Fec_Inicio_Vacaciones").HeaderAlignment = jgexAlignCenter
    .Columns("Fec_Inicio_Vacaciones").TextAlignment = jgexAlignCenter

    .Columns("Fec_Fin_Vacaciones").Width = 1200
    .Columns("Fec_Fin_Vacaciones").Caption = "Final Vacaciones"
    .Columns("Fec_Fin_Vacaciones").HeaderAlignment = jgexAlignCenter
    .Columns("Fec_Fin_Vacaciones").TextAlignment = jgexAlignCenter

    .Columns("Dias").Width = 700
    .Columns("Dias").Caption = "Dias"
    .Columns("Dias").HeaderAlignment = jgexAlignCenter
    .Columns("Dias").TextAlignment = jgexAlignCenter
    .Columns("Dias").Format = "#,##0"
            
    .Columns("Descripcion").Width = 2800
    .Columns("Descripcion").Caption = "Glosa"
    .Columns("Descripcion").HeaderAlignment = jgexAlignCenter
    .Columns("Descripcion").TextAlignment = jgexAlignLeft
    
    .Columns("Estado").Width = 1200
    .Columns("Estado").Caption = "Estado"
    .Columns("Estado").HeaderAlignment = jgexAlignCenter
    .Columns("Estado").TextAlignment = jgexAlignCenter
End With
End Sub


Private Sub dtpAnoMes_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then cmdBuscar.SetFocus
End Sub

Private Sub GridEX1_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
If Saccion <> "U" Or Saccion <> "I" Then
GridEX1.Col = 1
End If
End Sub











Private Sub Form_Load()
    Me.Top = 400
    Me.Left = (Screen.Width / 2) - (Me.Width / 2)
    Dim sSeguridad  As String
    
    dtpAnoMes.Value = Date
    sSeguridad = get_botones1(Me, vper, vemp, Me.Name)

    'FunctButt1.FunctionsUser = sSeguridad

End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
    Case "ADICIONAR"
        If Len(Txtcod_Fabrica.Text) = 0 Then Exit Sub
        If Len(Txt_Tipo.Text) = 0 Then Exit Sub
        
        Frm_Pago_Masivo_Vacaciones_Adicionar.Txtcod_Fabrica.Text = Txtcod_Fabrica.Text
        Frm_Pago_Masivo_Vacaciones_Adicionar.Txt_Tipo.Text = Txt_Tipo.Text
        Frm_Pago_Masivo_Vacaciones_Adicionar.Txt_Ano.Text = Format(dtpAnoMes.Value, "yyyy")
        Frm_Pago_Masivo_Vacaciones_Adicionar.Txt_Mes.Text = Format(dtpAnoMes.Value, "mm")
        Frm_Pago_Masivo_Vacaciones_Adicionar.Show 1
        Call Mostrar_Datos
    Case "IMPRIMIR"
        If GridEX1.RowCount = 0 Then Exit Sub
        Reporte_excel

    Case "SALIR"
        Unload Me

    End Select
End Sub

Sub Reporte_excel()
On Error GoTo ErrorImpresion
    Dim oo As Object
    Dim Dtipo As String
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open App.Path & "\FI_Pago_Masivo_Vacaciones.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", GridEX1.ADORecordset, Txt_Planilla, dtpAnoMes
    Screen.MousePointer = vbNormal
    oo.Visible = True
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte" & err.Description, vbCritical, "Impresion"
End Sub

Sub BUSCATRABAJADOR(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim rs As New ADODB.Recordset

Set oTipo.oParent = Me

If Tipo = 1 Then
    oTipo.SQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador ='" & TxtTip_Trabajador.Text & "' and cod_FABRICA = '" & scod_fabrica & "' and Fec_Cese is null "
ElseIf Tipo = 2 Then
    oTipo.SQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador='" & sTipo & "' and cod_trabajador like '%" & TxtCod_Trabajador.Text & "%' and cod_FABRICA = '" & scod_fabrica & "' and Fec_Cese is null"
    'oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador like '%" & TxtTip_Trabajador.Text & "%' and cod_trabajador like '%" & TxtCod_Trabajador.Text & "%' and cod_FABRICA = '" & Scod_Fabrica & "' and Fec_Cese is null"
Else
    oTipo.SQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where apellido_paterno  +  apellido_materno + Nombre_trabajador like '%" & Trim(TxtNom_Trabajador.Text) & "%' and cod_FABRICA = '" & scod_fabrica & "' and Fec_Cese is null"
End If

oTipo.Caption = "Buscar Trabajador"
oTipo.CARGAR_DATOS

oTipo.gexLista.Columns("Tipo").Width = 600
oTipo.gexLista.Columns("Codigo").Width = 1000
oTipo.gexLista.Columns("nombre").Width = 5000

If oTipo.gexLista.RowCount > 1 Then
    oTipo.Show vbModal
Else
    Codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Tipo").Index)
    Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("codigo").Index)
    TipoAdd = oTipo.gexLista.Value(oTipo.gexLista.Columns("nombre").Index)
End If

If Trim(Codigo) <> "" Then
    TxtTip_Trabajador.Text = Codigo
    TxtCod_Trabajador.Text = Descripcion
    TxtNom_Trabajador.Text = TipoAdd
    
    Codigo = "": Descripcion = "": TipoAdd = ""
    
End If

Unload oTipo
Set oTipo = Nothing
Set rs = Nothing
End Sub

Private Sub Txt_Tipo_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        If Trim(Me.Txt_Tipo.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR(3)
        Else
            Call Me.BUSCA_TIPTRABAJADOR(1)
        End If
        If Txt_Tipo <> "" Then dtpAnoMes.SetFocus
    End If

End Sub

Public Sub BUSCA_TIPTRABAJADOR(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Me.Txt_Tipo.Text) & "' and cod_fabrica='" & Txtcod_Fabrica & "'"
                    Me.Txt_Planilla.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.SQuery = "SELECT Tip_Planilla as 'Código', Descripción as 'Descripción' FROM Rh_Tipo_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Planilla.Text) & "%' and cod_fabrica='" & Txtcod_Fabrica & "' ORDER BY Descripción"
                    Else
                        oTipo.SQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla where cod_fabrica='" & Txtcod_Fabrica & "' ORDER BY Descripción"
                    End If
                    
                    oTipo.CARGAR_DATOS
                    oTipo.Show 1
                    
                    If Codigo <> "" Then
                        Me.Txt_Tipo = Trim(Codigo)
                        Me.Txt_Planilla = Trim(Descripcion)
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
                    cmdBuscar.SetFocus
    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO PLANILLA"
End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        BuscaFabrica 1
        If Txtcod_Fabrica <> "" Then
            Txt_Tipo.SetFocus
        End If
    End If
End Sub

Private Sub BuscaFabrica(Opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    strSQL = "Select Cod_Fabrica, Nom_Fabrica From TG_EMPRESA WHERE "
    Txtcod_Fabrica = Trim(Txtcod_Fabrica)
    TxtNom_Fabrica = Trim(TxtNom_Fabrica)
    sField = Txtcod_Fabrica
    Select Case Opcion
    Case 1: strSQL = strSQL & "Cod_Fabrica like '%" & Txtcod_Fabrica & "%'"
    Case 2: strSQL = strSQL & "Des_Fabrica like '%" & TxtNom_Fabrica & "%'"
    End Select
    
    Txtcod_Fabrica = ""
    TxtNom_Fabrica = ""

    With frmBusqGeneral
        Set .oParent = Me
        .SQuery = strSQL
        .CARGAR_DATOS
        
        Codigo = ".."
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            Txtcod_Fabrica = rstAux!COD_FABRICA
            TxtNom_Fabrica = rstAux!Nom_Fabrica
            If iRows = 1 And Opcion = 1 And _
            sField = "" Then
                Txtcod_Fabrica.Enabled = False
                TxtNom_Fabrica.Enabled = False
            End If
            'SendKeys "{TAB}"
        End If
    End With

    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub
