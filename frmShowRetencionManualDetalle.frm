VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form frmShowRetencionManualDetalle 
   Caption         =   "Detalle Certificado de Retencion - Manual"
   ClientHeight    =   6540
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8235
   LinkTopic       =   "Form1"
   ScaleHeight     =   6540
   ScaleWidth      =   8235
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraMarco 
      Caption         =   "Ingrese datos del Documento"
      Height          =   2685
      Left            =   1200
      TabIndex        =   2
      Top             =   1560
      Visible         =   0   'False
      Width           =   6075
      Begin VB.TextBox TxtRetencion 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Height          =   285
         Left            =   4380
         TabIndex        =   18
         Text            =   "0.00"
         Top             =   1590
         Width           =   1335
      End
      Begin VB.TextBox TxtImporte 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Height          =   285
         Left            =   1530
         TabIndex        =   17
         Text            =   "0.00"
         Top             =   1580
         Width           =   1095
      End
      Begin VB.TextBox txtCod_Moneda 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   1920
         Locked          =   -1  'True
         MaxLength       =   4
         TabIndex        =   12
         Top             =   1200
         Width           =   705
      End
      Begin VB.TextBox txtDes_TipDoc 
         BackColor       =   &H00C0FFFF&
         Height          =   285
         Left            =   2760
         TabIndex        =   9
         Top             =   480
         Width           =   2940
      End
      Begin VB.TextBox txtCod_TipDoc 
         BackColor       =   &H00C0FFFF&
         Height          =   285
         Left            =   1920
         MaxLength       =   4
         TabIndex        =   8
         Top             =   480
         Width           =   705
      End
      Begin VB.TextBox txtNum_Docum 
         BackColor       =   &H00C0FFFF&
         Height          =   285
         Left            =   3840
         MaxLength       =   8
         TabIndex        =   4
         Top             =   860
         Width           =   1880
      End
      Begin VB.TextBox txtSer_Docum 
         BackColor       =   &H00C0FFFF&
         Height          =   285
         Left            =   1920
         MaxLength       =   4
         TabIndex        =   3
         Top             =   860
         Width           =   705
      End
      Begin FunctionsButtons.FunctButt FunctButt3 
         Height          =   480
         Left            =   1920
         TabIndex        =   5
         Top             =   2040
         Width           =   2085
         _ExtentX        =   3678
         _ExtentY        =   847
         Custom          =   $"frmShowRetencionManualDetalle.frx":0000
         Orientacion     =   0
         Style           =   1
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1000
         ControlHeigth   =   450
         ControlSeparator=   40
      End
      Begin MSComCtl2.DTPicker DpFec_EmiDoc 
         Height          =   285
         Left            =   4380
         TabIndex        =   14
         Top             =   1205
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   503
         _Version        =   393216
         CalendarBackColor=   12648447
         Format          =   91357185
         CurrentDate     =   42296
      End
      Begin VB.Label Lbl1 
         Caption         =   "Moneda :"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   16
         Top             =   1240
         Width           =   1455
      End
      Begin VB.Label Lbl1 
         Caption         =   "Fecha Emisión :"
         Height          =   255
         Index           =   7
         Left            =   2760
         TabIndex        =   15
         Top             =   1275
         Width           =   1455
      End
      Begin VB.Label Lbl1 
         Caption         =   "Retención SOL :"
         Height          =   255
         Index           =   5
         Left            =   2760
         TabIndex        =   13
         Top             =   1605
         Width           =   1215
      End
      Begin VB.Label Lbl1 
         Caption         =   "Importe Total :"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   11
         Top             =   1605
         Width           =   1095
      End
      Begin VB.Label Lbl1 
         Caption         =   "Tipo Documento :"
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   10
         Top             =   495
         Width           =   1335
      End
      Begin VB.Label Lbl1 
         Caption         =   "Numero :"
         Height          =   255
         Index           =   4
         Left            =   2760
         TabIndex        =   7
         Top             =   885
         Width           =   855
      End
      Begin VB.Label Lbl1 
         AutoSize        =   -1  'True
         Caption         =   "Serie :"
         Height          =   195
         Index           =   3
         Left            =   120
         TabIndex        =   6
         Top             =   880
         Width           =   450
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   5235
      Left            =   30
      TabIndex        =   0
      Top             =   30
      Width           =   8160
      _ExtentX        =   14393
      _ExtentY        =   9234
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      HoldSortSettings=   -1  'True
      DefaultGroupMode=   1
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmShowRetencionManualDetalle.frx":0099
      Column(2)       =   "frmShowRetencionManualDetalle.frx":0161
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmShowRetencionManualDetalle.frx":0205
      FormatStyle(2)  =   "frmShowRetencionManualDetalle.frx":033D
      FormatStyle(3)  =   "frmShowRetencionManualDetalle.frx":03ED
      FormatStyle(4)  =   "frmShowRetencionManualDetalle.frx":04A1
      FormatStyle(5)  =   "frmShowRetencionManualDetalle.frx":0579
      FormatStyle(6)  =   "frmShowRetencionManualDetalle.frx":0631
      FormatStyle(7)  =   "frmShowRetencionManualDetalle.frx":0711
      FormatStyle(8)  =   "frmShowRetencionManualDetalle.frx":07BD
      ImageCount      =   0
      PrinterProperties=   "frmShowRetencionManualDetalle.frx":086D
   End
   Begin FunctionsButtons.FunctButt FunctButt4 
      Height          =   690
      Left            =   2280
      TabIndex        =   1
      Top             =   5520
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   1217
      Custom          =   $"frmShowRetencionManualDetalle.frx":0A45
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   670
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmShowRetencionManualDetalle"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public sCod_TipAne As String
Public sCod_Anexo As String
Public sNum_Corre As String
Public sNum_Corre_Certificado As String
Public sTipo_Cambio As Double
Public sAccion As String

Public Codigo, DESCRIPCION, TipoAdd As String

Sub Buscar()
On Error GoTo ErrBuscar
Dim strSQL As String

strSQL = "Select Cod_TipDoc, " & _
        "Ser_Docum, " & _
        "Num_Docum, " & _
        "Fec_EmiDoc, " & _
        "Num_Corre, " & _
        "Cod_Moneda, " & _
        "Case when Cod_Moneda='SOL' then Importe_Sol else Importe_Dol end as Importe, " & _
        "Retencion_Sol, " & _
        "Num_Corre_Certificado " & _
        "From FI_Certificado_Manual_Detalle " & _
        "where  Num_Corre_Certificado='" & sNum_Corre_Certificado & "' " & _
        "order by Cod_TipDoc, Ser_Docum,Num_Docum"
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

Exit Sub
ErrBuscar:
    MsgBox err.Description, vbCritical, "Busqueda"
End Sub


Private Sub ValidaDocumento(vTipo As Integer)
Dim Rs As New ADODB.Recordset, strSQL As String

sNum_Corre = ""

    strSQL = "Select Num_Corre, " & _
             "Fec_EmiDoc, " & _
             "Cod_TipAnEX, " & _
             "Cod_ANXO, " & _
             "Cod_TipDoc, " & _
             "Ser_Docum, " & _
             "Num_Docum, " & _
             "Cod_Moneda, " & _
             "case when Cod_Moneda='SOL' then Sol_ImpTot else Dol_ImpTot end as Importe " & _
             " " & _
             "from cn_docum " & _
             "where Cod_TipDoc ='" & txtCod_TipDoc.Text & "' " & _
             "and Ser_Docum ='" & txtSer_Docum.Text & "' " & _
             "and right(rtrim(Num_Docum),6) ='" & Right(RTrim(txtNum_Docum.Text), 6) & "'"
             
    Set Rs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    If Rs.EOF Then MsgBox "El documento ingresado NO Existe...": txtCod_Moneda.Text = "": TxtImporte.Text = "": TxtRetencion.Text = "": Exit Sub
    If sCod_TipAne = Rs(2) And sCod_Anexo = Rs(3) Then
       If vTipo = 1 Then
          DpFec_EmiDoc.Value = Rs(1)
          TxtImporte.Text = Format(Rs(8), "#,##0.00")
       End If
       txtCod_Moneda.Text = Rs(7)
       sNum_Corre = Rs(0)
    Else
       MsgBox "El documento no pertenece al Anexo..."
    End If
End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            Call Grabar
        Case "CANCELAR"
            Me.fraMarco.Visible = False
    End Select
End Sub

Private Sub FunctButt4_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ADICIONAR"
            Me.fraMarco.Visible = True
            Call Habilitar(True)
            sAccion = "I"
            txtCod_TipDoc.SetFocus
        Case "ELIMINAR"
         
            txtCod_TipDoc.Text = GridEX1.Value(GridEX1.Columns("Cod_TipDoc").Index)
            txtDes_TipDoc.Text = "" 'GridEX1.Value(GridEX1.Columns("Ser_Docum").Index)
            txtSer_Docum.Text = GridEX1.Value(GridEX1.Columns("Ser_Docum").Index)
            txtNum_Docum.Text = GridEX1.Value(GridEX1.Columns("Num_Docum").Index)
            txtCod_Moneda.Text = GridEX1.Value(GridEX1.Columns("Cod_Moneda").Index)
            DpFec_EmiDoc.Value = GridEX1.Value(GridEX1.Columns("Fec_EmiDoc").Index)
            TxtImporte.Text = Format(GridEX1.Value(GridEX1.Columns("Importe").Index), "#,##0.00")
            TxtRetencion.Text = Format(GridEX1.Value(GridEX1.Columns("Retencion_Sol").Index), "#,##0.00")
            sNum_Corre = GridEX1.Value(GridEX1.Columns("Num_Corre").Index)
            sNum_Corre_Certificado = GridEX1.Value(GridEX1.Columns("Num_Corre_Certificado").Index)
            
            Call Habilitar(False)
            sAccion = "D"
            Me.fraMarco.Visible = True
        Case "SALIR"
            Unload Me
    End Select
End Sub
Private Sub Habilitar(Estado As Boolean)
    txtCod_TipDoc.Enabled = Estado
    txtDes_TipDoc.Enabled = Estado
    txtSer_Docum.Enabled = Estado
    txtNum_Docum.Enabled = Estado
    txtCod_Moneda.Enabled = Estado
    DpFec_EmiDoc.Enabled = Estado
    TxtImporte.Enabled = Estado
    TxtRetencion.Enabled = Estado
End Sub

Private Sub Limpiar()
    txtCod_TipDoc.Text = ""
    txtDes_TipDoc.Text = ""
    txtSer_Docum.Text = ""
    txtNum_Docum.Text = ""
    txtCod_Moneda.Text = ""
    TxtImporte.Text = ""
    TxtRetencion.Text = ""
End Sub
Private Sub Grabar()
On Error GoTo err
Dim sSQL As String
Dim vResp As String
vResp = MsgBox("Esta seguro de Continuar ?", vbYesNo + vbQuestion)

If vResp = vbNo Then Exit Sub


Call ValidaDocumento(2)
sSQL = "FI_Man_Certificado_Pagos_Manual_Detalle '$', '$', '$', '$', $, $, '$', $"
sSQL = VBsprintf(sSQL, sAccion, sNum_Corre_Certificado, sNum_Corre, DpFec_EmiDoc.Value, sTipo_Cambio, CDbl(TxtRetencion.Text), txtCod_Moneda, CDbl(TxtImporte))
   
ExecuteCommandSQL cCONNECT, sSQL
Mensaje KMESSAGE_INF_PROCESS_SATISFACTO
Me.fraMarco.Visible = False
Call Buscar

Exit Sub
err:
    errores err.Number
End Sub

Private Sub txtCod_TipDoc_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then

            Set frmBusqGeneral3.oParent = Me
                frmBusqGeneral3.SQuery = "SELECT COD_TIPDOC AS CODIGO, DES_TIPDOC AS DESCRIPCION , DOC_SUNAT AS TIPO FROM CN_TIPOSDOCUM WHERE COD_TIPDOC LIKE '%" & Trim(txtCod_TipDoc.Text) & "%'"
                frmBusqGeneral3.CARGAR_DATOS
                If frmBusqGeneral3.gexLista.RowCount > 1 Then
                    frmBusqGeneral3.Caption = "Tipo de documento SUNAT"
                    frmBusqGeneral3.Show 1
                Else
                    Codigo = frmBusqGeneral3.gexLista.Value(frmBusqGeneral3.gexLista.Columns("CODIGO").Index)
                    DESCRIPCION = frmBusqGeneral3.gexLista.Value(frmBusqGeneral3.gexLista.Columns("DESCRIPCION").Index)
                End If
                Unload frmBusqGeneral3
                Set frmBusqGeneral3 = Nothing
            If Codigo <> "" Then
                txtCod_TipDoc.Text = Codigo
                txtDes_TipDoc.Text = DESCRIPCION
                txtSer_Docum.SetFocus
                                
            Else
                txtCod_TipDoc.Text = ""
                txtDes_TipDoc.Text = ""
            End If
            Codigo = ""
            DESCRIPCION = ""
    End If
End Sub

Private Sub txtImporte_KeyPress(KeyAscii As Integer)
    SoloNumeros TxtRetencion, KeyAscii, True, 2, 9
End Sub

Private Sub txtNum_Docum_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 And Len(txtNum_Docum) > 0 Then Call ValidaDocumento(1): SendKeys "{TAB}"
  If KeyAscii >= 48 And KeyAscii <= 57 _
    Or KeyAscii = 8 Or KeyAscii = 13 Then Else KeyAscii = 0
End Sub

Private Sub TxtRetencion_KeyPress(KeyAscii As Integer)
    SoloNumeros TxtRetencion, KeyAscii, True, 2, 9
End Sub

Private Sub txtSer_Docum_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 And Len(txtSer_Docum) > 0 Then txtSer_Docum.Text = String(3 - Len(txtSer_Docum), "0") + txtSer_Docum.Text: SendKeys "{TAB}"
  If KeyAscii >= 48 And KeyAscii <= 57 _
    Or KeyAscii = 8 Or KeyAscii = 13 Then Else KeyAscii = 0
End Sub
