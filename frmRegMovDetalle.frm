VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{144A86C7-1AF0-44BA-9AA8-AF3AAF6043B8}#1.0#0"; "NumBox.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmRegMovDetalle 
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   5820
   ClientLeft      =   645
   ClientTop       =   1335
   ClientWidth     =   10125
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   5820
   ScaleWidth      =   10125
   Begin VB.Frame fraCobranza 
      Caption         =   "Asociar Documentos de Cobranza"
      Height          =   1620
      Left            =   2670
      TabIndex        =   19
      Top             =   2085
      Visible         =   0   'False
      Width           =   4800
      Begin VB.TextBox txtSecuencia_cobranza 
         Height          =   285
         Left            =   3420
         TabIndex        =   20
         Top             =   315
         Width           =   750
      End
      Begin NumBoxProject.NumBox inpFec_Cobranza 
         Height          =   285
         Left            =   1185
         TabIndex        =   21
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
      Begin FunctionsButtons.FunctButt FunctButt4 
         Height          =   510
         Left            =   1155
         TabIndex        =   22
         Top             =   840
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   "0~0~GRABAR~True~True~&Grabar~0~0~1~~0~False~False~&Grabar~~1~0~CANCELAR~True~True~&Cancelar~0~0~2~~0~False~False~&Cancelar~"
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Sec. :"
         Height          =   195
         Left            =   2775
         TabIndex        =   24
         Top             =   345
         Width           =   420
      End
      Begin VB.Label Label3 
         Caption         =   "Fecha"
         Height          =   255
         Left            =   540
         TabIndex        =   23
         Top             =   330
         Width           =   525
      End
   End
   Begin VB.Frame fraChequeDevuelto 
      Caption         =   "Adicionar Cheque Devuelto (Cobranzas)"
      Height          =   1695
      Left            =   2595
      TabIndex        =   14
      Top             =   960
      Visible         =   0   'False
      Width           =   5010
      Begin VB.TextBox txtNum_Docum 
         Height          =   285
         Left            =   3165
         TabIndex        =   18
         Top             =   390
         Width           =   1245
      End
      Begin VB.TextBox txtSer_Docum 
         Height          =   285
         Left            =   2565
         TabIndex        =   17
         Top             =   390
         Width           =   510
      End
      Begin FunctionsButtons.FunctButt FunctButt3 
         Height          =   510
         Left            =   1215
         TabIndex        =   16
         Top             =   930
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   "0~0~GRABAR~True~True~&Grabar~0~0~1~~0~False~False~&Grabar~~1~0~CANCELAR~True~True~&Cancelar~0~0~2~~0~False~False~&Cancelar~"
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label1 
         Caption         =   "Seleccione Cheque Devuelto"
         Height          =   255
         Left            =   360
         TabIndex        =   15
         Top             =   420
         Width           =   2190
      End
   End
   Begin VB.Frame fraCanjedeServicios 
      Caption         =   "Asociar Canje de Servicios"
      Height          =   1620
      Left            =   2655
      TabIndex        =   8
      Top             =   3525
      Visible         =   0   'False
      Width           =   4800
      Begin VB.TextBox txtSecuencia 
         Height          =   285
         Left            =   3420
         TabIndex        =   9
         Top             =   315
         Width           =   750
      End
      Begin NumBoxProject.NumBox inpFec_Emi 
         Height          =   285
         Left            =   1185
         TabIndex        =   10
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
         TabIndex        =   11
         Top             =   840
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   "0~0~GRABAR~True~True~&Grabar~0~0~1~~0~False~False~&Grabar~~1~0~CANCELAR~True~True~&Cancelar~0~0~2~~0~False~False~&Cancelar~"
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label2 
         Caption         =   "Fecha"
         Height          =   255
         Left            =   540
         TabIndex        =   13
         Top             =   330
         Width           =   525
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         Caption         =   "Sec. :"
         Height          =   195
         Left            =   2775
         TabIndex        =   12
         Top             =   345
         Width           =   420
      End
   End
   Begin VB.TextBox Text2 
      Alignment       =   2  'Center
      BackColor       =   &H00C0FFFF&
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   315
      Left            =   7440
      TabIndex        =   7
      Text            =   "Diferencia"
      Top             =   4635
      Width           =   1230
   End
   Begin VB.TextBox txtDiferencia 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   315
      Left            =   8700
      TabIndex        =   6
      Text            =   "0"
      Top             =   4635
      Width           =   1350
   End
   Begin VB.TextBox Text4 
      Alignment       =   2  'Center
      BackColor       =   &H00C0FFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   315
      Left            =   3870
      TabIndex        =   5
      Text            =   "Total Haber"
      Top             =   4635
      Width           =   1230
   End
   Begin VB.TextBox Text3 
      Alignment       =   2  'Center
      BackColor       =   &H00C0FFFF&
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   315
      Left            =   120
      TabIndex        =   4
      Text            =   "Total Debe"
      Top             =   4635
      Width           =   1230
   End
   Begin VB.TextBox txtHaber 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   315
      Left            =   5115
      TabIndex        =   3
      Text            =   "0"
      Top             =   4635
      Width           =   1350
   End
   Begin VB.TextBox txtDebe 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   315
      Left            =   1365
      TabIndex        =   2
      Text            =   "0"
      Top             =   4635
      Width           =   1350
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   75
      TabIndex        =   1
      Top             =   5160
      Width           =   10050
      _ExtentX        =   17727
      _ExtentY        =   900
      Custom          =   $"frmRegMovDetalle.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4545
      Left            =   120
      TabIndex        =   0
      Top             =   45
      Width           =   9930
      _ExtentX        =   17515
      _ExtentY        =   8017
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "frmRegMovDetalle.frx":0254
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmRegMovDetalle.frx":05A6
      Column(2)       =   "frmRegMovDetalle.frx":066E
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmRegMovDetalle.frx":0712
      FormatStyle(2)  =   "frmRegMovDetalle.frx":084A
      FormatStyle(3)  =   "frmRegMovDetalle.frx":08FA
      FormatStyle(4)  =   "frmRegMovDetalle.frx":09AE
      FormatStyle(5)  =   "frmRegMovDetalle.frx":0A86
      FormatStyle(6)  =   "frmRegMovDetalle.frx":0B3E
      FormatStyle(7)  =   "frmRegMovDetalle.frx":0C1E
      FormatStyle(8)  =   "frmRegMovDetalle.frx":10D6
      ImageCount      =   1
      ImagePicture(1) =   "frmRegMovDetalle.frx":1522
      PrinterProperties=   "frmRegMovDetalle.frx":1874
   End
End
Attribute VB_Name = "frmRegMovDetalle"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public strSQL As String, intNum_Transaccion As Long, strCod_Transaccion As String
Public sFlg_ChequeDiversos As String
Public Codigo As String
Public DESCRIPCION As String
Public TipoAdd As String
Dim sNum_CorreChequeDevuelto As String

Public Function Buscar() As Boolean

On Error GoTo errores
Dim colTemp As JSColumn

txtDebe.Text = 0: txtHaber = 0: txtDiferencia = 0

Set GridEx1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

GridEx1.Columns("Num_Transaccion").Visible = False
GridEx1.Columns("Secuencia").Caption = "Sec"
GridEx1.Columns("Secuencia").Width = 435
GridEx1.Columns("Cod_Concepto_Finanzas").Width = 525
GridEx1.Columns("Cod_Concepto_Finanzas").Caption = "Cod_Concepto"
GridEx1.Columns("Des_Concepto_Finanzas").Width = 2730
GridEx1.Columns("Des_Concepto_Finanzas").Caption = "Descripcion"
GridEx1.Columns("Flg_Editable").Visible = False
GridEx1.Columns("Importe").Width = 1000
GridEx1.Columns("Importe").Format = "###,###.00"
GridEx1.Columns("Flg_Debe_Haber").Width = 1020
GridEx1.Columns("Flg_Debe_Haber").Caption = "Debe Haber"
GridEx1.Columns("Num_Doc_Pago").Width = 1320
GridEx1.Columns("Num_Doc_Cobranza").Width = 1620
GridEx1.Columns("Num_Doc_Financiamiento").Width = 2010
GridEx1.Columns("Observaciones").Width = 1500
GridEx1.Columns("Num_Corre_Otros").Visible = False
'GridEX1.Columns("Num_Cuota").Visible = False

GridEx1.GroupFooterStyle = jgexTotalsGroupFooter
Set colTemp = GridEx1.Columns("IMPORTE")
colTemp.AggregateFunction = jgexSum
colTemp.TotalRowPrefix = ""

If GridEx1.RowCount > 0 Then
    txtDebe.Text = GridEx1.Value(GridEx1.Columns("total_debe").Index)
    txtHaber.Text = GridEx1.Value(GridEx1.Columns("total_haber").Index)
    txtDiferencia.Text = GridEx1.Value(GridEx1.Columns("diferencia").Index)
End If

Exit Function
Resume
errores:
    errores err.Number
End Function

Private Sub Form_Load()
  FunctButt1.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name) & "/SALIR"
End Sub

Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)

Dim lvSql As String

On Error GoTo DrpDepurar

Select Case ActionName
Case Is = "ADICIONAR"
  Load frmRegMovDetalleTrans
  With frmRegMovDetalleTrans
    Set .oParent = Me
    .Caption = "Adicion " + Me.Caption
    .intNum_Transaccion = intNum_Transaccion
    .IntSecuencia = 0
    .strCod_Transaccion = strCod_Transaccion
    .StrOption = "I"
    .Prestamos = GridEx1.Value(GridEx1.Columns("FLG_PRESTAMOS").Index)
    .txtTipo_Cambio = DevuelveCampo("Select Tipo_Cambio From FI_Movimientos_Bancarios Where Num_Transaccion = " & intNum_Transaccion, cCONNECT)
    .txtOtro_Tipo_Cambio = DevuelveCampo("Select Tipo_Cambio_Otros From FI_Movimientos_Bancarios Where Num_Transaccion = " & intNum_Transaccion, cCONNECT)
    .txtObservacion.Text = DevuelveCampo("Select Observaciones From FI_Movimientos_Bancarios Where Num_Transaccion = " & intNum_Transaccion, cCONNECT)
    If UCase(sFlg_ChequeDiversos) = "S" Then
        .txtCod_Contrapartida.Enabled = False
        .txtDes_Contrapartida.Enabled = False
    End If
    If (GridEx1.Value(GridEx1.Columns("FLG_PRESTAMOS").Index)) = "S" Then
        .lbCuota.Visible = True
        .txtNum_Cuota.Visible = True
        .Label11.Visible = True
        .dtpFecha.Visible = True
        .lbCuota.Enabled = True
        .txtNum_Cuota.Enabled = True
        .Label11.Enabled = True
        .dtpFecha.Enabled = True
    Else
        .Label11.Enabled = False
        .dtpFecha.Enabled = False
        .Label11.Visible = False
        .dtpFecha.Visible = False
        
    End If
    .Show 1
    If .IntSecuencia <> 0 Then
      Buscar
      Call GridEx1.Find(GridEx1.Columns("Secuencia").Index, jgexEqual, .IntSecuencia)
    End If
  End With

Case Is = "MODIFICAR"

  If GridEx1.RowCount = 0 Then Exit Sub
  
  If GridEx1.Value(GridEx1.Columns("Flg_Editable").Index) = "N" Then
    MsgBox "Este Concepto no se puede Modificar", vbInformation, "AVISO"
    Exit Sub
  End If
  
  Load frmRegMovDetalleTrans
  With frmRegMovDetalleTrans
    Set .oParent = Me
    .Caption = "Modifica " + Me.Caption
    .StrOption = "U"
    .intNum_Transaccion = GridEx1.Value(GridEx1.Columns("Num_Transaccion").Index)
    .IntSecuencia = GridEx1.Value(GridEx1.Columns("Secuencia").Index)
    .txtConcepto_Cod = GridEx1.Value(GridEx1.Columns("Cod_Concepto_Finanzas").Index)
    .txtConcepto_Des = GridEx1.Value(GridEx1.Columns("Des_Concepto_Finanzas").Index)
    .Prestamos = GridEx1.Value(GridEx1.Columns("FLG_PRESTAMOS").Index)
    .Cambio_Transaccion '_s (GridEX1.Value(GridEX1.Columns("FLG_PRESTAMOS").Index))
    .txtConcepto_Cod.Enabled = False
    .txtConcepto_Des.Enabled = False
    .txtTipo_Cambio = GridEx1.Value(GridEx1.Columns("Tipo_Cambio").Index)
    .txtOtro_Tipo_Cambio = GridEx1.Value(GridEx1.Columns("Tipo_Cambio_Otros").Index)
    .txt_Importe = GridEx1.Value(GridEx1.Columns("Importe").Index)
    .txtCod_TipDoc = GridEx1.Value(GridEx1.Columns("Cod_TipDoc_Movim").Index)
    .txtDes_TipDoc = GridEx1.Value(GridEx1.Columns("Des_Doc").Index)
    .txtSer_Docum = GridEx1.Value(GridEx1.Columns("Ser_Docum_Movim").Index)
    .txtNum_Docum = GridEx1.Value(GridEx1.Columns("Num_Docum_Movim").Index)
    .txtObservacion = GridEx1.Value(GridEx1.Columns("Observaciones").Index)
    If GridEx1.Value(GridEx1.Columns("Num_Corre_Otros").Index) <> "" Then
      .strNum_Corre_Otros = GridEx1.Value(GridEx1.Columns("Num_Corre_Otros").Index)
      .txtNro_Doc_Otros = GridEx1.Value(GridEx1.Columns("Num_Doc_Financiamiento").Index)
      .txtNum_Cuota = GridEx1.Value(GridEx1.Columns("Num_Cuota").Index)
      .txtNro_Doc_Otros.Enabled = False
      If (GridEx1.Value(GridEx1.Columns("FLG_PRESTAMOS").Index)) = "N" Then
      .txtNum_Cuota.Enabled = False
      End If
      .txtKilos_Amortizados = GridEx1.Value(GridEx1.Columns("Kilos_Amortizados").Index)
      .txtFardos_Amortizados = GridEx1.Value(GridEx1.Columns("Nro_Fardos_Amortizados").Index)
    End If
    .txtCod_Contrapartida.Visible = False
    .txtDes_Contrapartida.Visible = False
    .txtCod_Contrapartida.Text = ""
    .txtDes_Contrapartida.Text = ""
    .Label6.Visible = False
    If UCase(sFlg_ChequeDiversos) = "S" Then
        .txt_Importe.Locked = True
        .txtTipo_Cambio.Locked = True
        .txtOtro_Tipo_Cambio.Locked = True
    End If
    If (GridEx1.Value(GridEx1.Columns("FLG_PRESTAMOS").Index)) = "S" Then
        .lbCuota.Visible = True
        .txtNum_Cuota.Visible = True
        .Label11.Visible = True
        .dtpFecha.Visible = True
        .lbCuota.Enabled = True
        .txtNum_Cuota.Enabled = True
        .Label11.Enabled = True
        .dtpFecha.Enabled = True
    Else
        .Label11.Enabled = False
        .dtpFecha.Enabled = False
        .Label11.Visible = False
        .dtpFecha.Visible = False
        
    End If
    .Show 1
    Buscar
    Call GridEx1.Find(GridEx1.Columns("Secuencia").Index, jgexEqual, .IntSecuencia)
  End With
Case Is = "LETRAS"
  Load frmRegMovDetalleTransLet
  With frmRegMovDetalleTransLet
    .Caption = "Adicion " + Me.Caption
    .intNum_Transaccion = intNum_Transaccion
    .txtBanco_Origen_Cod = DevuelveCampo("select Cod_Banco from fi_movimientos_bancarios where num_transaccion = " & intNum_Transaccion, cCONNECT)
    .txtBanco_Origen_Des = DevuelveCampo("select Nom_Banco from tg_banco where Cod_Banco = '" & .txtBanco_Origen_Cod & "'", cCONNECT)
    .CARGA_DOCS_PENDIENTES
    .Show 1
    Buscar
  End With

Case Is = "ELIMINAR"

  If GridEx1.RowCount = 0 Then Exit Sub
  
  If GridEx1.Value(GridEx1.Columns("Flg_Editable").Index) = "N" Then
    MsgBox "Este Concepto no se puede Eliminar", vbInformation, "AVISO"
    Exit Sub
  End If

  If UCase(sFlg_ChequeDiversos) = "S" Then
    Aviso "Tipo de Movimientos no permite eliminar. Utilice Reversión", 1
    Exit Sub
  End If
  
  If MsgBox("Esta Seguro de Eliminar este Registro", vbYesNo, "ADVERTENCIA") = vbYes Then
    lvSql = "Fi_Man_Movimientos_Bancarios_Detalle_Trasferencias '" & "D" & "'," & _
    GridEx1.Value(GridEx1.Columns("Num_Transaccion").Index) & "," & _
    GridEx1.Value(GridEx1.Columns("Secuencia").Index)
    ExecuteCommandSQL cCONNECT, lvSql
    Buscar
  End If
Case Is = "ADDCANJE"
  If GridEx1.RowCount = 0 Then Exit Sub
  
  If UCase(sFlg_ChequeDiversos) = "S" Then
      Me.fraCanjedeServicios.Visible = True
  End If
Case Is = "ADDCHEQUEDEV"
    Me.fraChequeDevuelto.Visible = True
    
Case Is = "DOCCLIENTE"
    Me.fraCobranza.Visible = True
Case Is = "SALIR"
  Unload Me
End Select

Exit Sub
Resume
DrpDepurar:

errores err.Number

End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "GRABAR"
            AsociarCanje
        Case "CANCELAR"
            Me.fraCanjedeServicios.Visible = False
    End Select
End Sub

Private Sub AsociarCanje()
On Error GoTo errx
Dim ssql As String

ssql = "FI_Asociar_Canje_Cheques_Diversos $,'$',$,'$'"
ssql = VBsprintf(ssql, intNum_Transaccion, inpFec_Emi.Text, txtSecuencia.Text, ComputerName())

ExecuteCommandSQL cCONNECT, ssql
Me.fraCanjedeServicios.Visible = False
Me.Buscar

Exit Sub
errx:
    errores err.Number
End Sub


Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "GRABAR"
            GrabarChequeDevuelto
        Case "CANCELAR"
            Me.fraChequeDevuelto.Visible = False
    End Select
End Sub

Private Sub FunctButt4_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "GRABAR"
            AsociarCobranza
        Case "CANCELAR"
            Me.fraCobranza.Visible = False
    End Select
End Sub

Private Sub inpFec_Emi_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        txtSecuencia.SetFocus
    End If
End Sub

Private Sub txtSecuencia_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        FunctButt2.SetFocus
    End If
End Sub


Private Sub GrabarChequeDevuelto()
On Error GoTo errx
Dim ssql As String

ssql = "FI_Grabar_Cheque_Devuelto $,'$'"
ssql = VBsprintf(ssql, intNum_Transaccion, sNum_CorreChequeDevuelto)

ExecuteCommandSQL cCONNECT, ssql
Me.fraChequeDevuelto.Visible = False
Me.Buscar

Exit Sub
errx:
    errores err.Number
End Sub

Private Sub txtSer_Docum_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        Bucar_ChequeDevuelto
    End If
End Sub

Private Sub Bucar_ChequeDevuelto()
On Error GoTo errx

Dim oTipo As New frmBusqGeneral
Dim Rs As New ADODB.Recordset
Set oTipo.oParent = Me

oTipo.sQuery = "SELECT Ser_Docum as Código, Num_Docum_ventas as Descripción , Num_Corre  FROM CN_VENTAS WHERE COD_TIPDOC ='PT' AND FLG_STATUS_PAGO ='P'"

oTipo.Cargar_Datos
oTipo.DGridLista.Tag = "CD"
oTipo.Show 1
If Codigo <> "" Then
    txtSer_Docum.Text = Trim(Codigo)
    txtNum_Docum.Text = Trim(DESCRIPCION)
    sNum_CorreChequeDevuelto = Trim(TipoAdd)
    FunctButt3.SetFocus
    
End If
Codigo = "": DESCRIPCION = "": TipoAdd = ""
Set oTipo = Nothing
Set Rs = Nothing

Exit Sub

errx:
    errores err.Number
End Sub

Private Sub AsociarCobranza()
On Error GoTo errx
Dim ssql As String

ssql = "FI_Asociar_Documentos_Clientes $,'$',$,'$'"
ssql = VBsprintf(ssql, intNum_Transaccion, inpFec_Cobranza.Text, txtSecuencia_cobranza.Text, ComputerName())

ExecuteCommandSQL cCONNECT, ssql
Me.fraCobranza.Visible = False
Me.Buscar

Exit Sub
errx:
    errores err.Number
End Sub

