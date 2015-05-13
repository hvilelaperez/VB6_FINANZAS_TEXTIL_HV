VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form frmShowRetencionManualAdicionar 
   Caption         =   "Certificado de Retencion - Manual"
   ClientHeight    =   3075
   ClientLeft      =   345
   ClientTop       =   885
   ClientWidth     =   11505
   Icon            =   "frmShowRetencionManualAdicionar.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3075
   ScaleWidth      =   11505
   Begin MSComCtl2.DTPicker DpFec_EmiDoc 
      Height          =   285
      Left            =   10050
      TabIndex        =   26
      Top             =   240
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   503
      _Version        =   393216
      Format          =   173277185
      CurrentDate     =   42296
   End
   Begin VB.TextBox TxtImporteTotal 
      Alignment       =   1  'Right Justify
      BackColor       =   &H80000014&
      Enabled         =   0   'False
      Height          =   285
      Left            =   9960
      MaxLength       =   4
      TabIndex        =   24
      Text            =   "0.00"
      Top             =   1320
      Width           =   1425
   End
   Begin VB.TextBox TxtTipo_Cambio 
      Alignment       =   1  'Right Justify
      BackColor       =   &H80000014&
      Enabled         =   0   'False
      Height          =   285
      Left            =   6240
      MaxLength       =   10
      TabIndex        =   23
      Text            =   "0.000"
      Top             =   1320
      Width           =   855
   End
   Begin VB.TextBox TxtNum_Corre_Certificado 
      Height          =   375
      Left            =   240
      TabIndex        =   22
      Top             =   2400
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox txtGlosa 
      BackColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   1635
      MaxLength       =   100
      TabIndex        =   10
      Top             =   1800
      Width           =   9745
   End
   Begin VB.TextBox txtDes_Moneda 
      BackColor       =   &H80000014&
      Height          =   285
      Left            =   2360
      TabIndex        =   9
      Top             =   1320
      Width           =   2540
   End
   Begin VB.TextBox txtCod_Moneda 
      BackColor       =   &H80000014&
      Height          =   285
      Left            =   1635
      MaxLength       =   4
      TabIndex        =   8
      Top             =   1320
      Width           =   720
   End
   Begin VB.TextBox txtNum_AnoReg 
      BackColor       =   &H80000014&
      Height          =   285
      Left            =   6240
      MaxLength       =   4
      TabIndex        =   2
      Top             =   240
      Width           =   600
   End
   Begin VB.TextBox txtNum_MesReg 
      BackColor       =   &H80000014&
      Height          =   285
      Left            =   7680
      MaxLength       =   2
      TabIndex        =   3
      Top             =   240
      Width           =   420
   End
   Begin VB.TextBox txtCod_Anexo 
      BackColor       =   &H80000014&
      Height          =   285
      Left            =   6240
      MaxLength       =   4
      TabIndex        =   6
      Top             =   780
      Width           =   600
   End
   Begin VB.TextBox txtDes_Anexo 
      BackColor       =   &H80000014&
      Height          =   285
      Left            =   6860
      MaxLength       =   30
      TabIndex        =   7
      Top             =   780
      Width           =   4530
   End
   Begin VB.TextBox txtDes_TipAne 
      BackColor       =   &H80000014&
      Height          =   285
      Left            =   2010
      MaxLength       =   30
      TabIndex        =   5
      Top             =   780
      Width           =   2880
   End
   Begin VB.TextBox txtCod_TipAne 
      BackColor       =   &H80000014&
      Height          =   285
      Left            =   1635
      MaxLength       =   2
      TabIndex        =   4
      Text            =   "P"
      Top             =   780
      Width           =   360
   End
   Begin VB.TextBox txtNum_Docum 
      BackColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   2520
      MaxLength       =   8
      TabIndex        =   1
      Top             =   240
      Width           =   2355
   End
   Begin VB.TextBox txtSer_Docum 
      BackColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   915
      MaxLength       =   3
      TabIndex        =   0
      Top             =   240
      Width           =   600
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   675
      Left            =   4800
      TabIndex        =   25
      Top             =   2280
      Width           =   2085
      _ExtentX        =   3678
      _ExtentY        =   1191
      Custom          =   $"frmShowRetencionManualAdicionar.frx":030A
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1000
      ControlHeigth   =   650
      ControlSeparator=   40
   End
   Begin VB.Label Label1 
      Caption         =   "Importe Total :"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   8600
      TabIndex        =   21
      Top             =   1340
      Width           =   1455
   End
   Begin VB.Label Label32 
      Caption         =   "Glosa :"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   120
      TabIndex        =   20
      Top             =   1815
      Width           =   1215
   End
   Begin VB.Label Label11 
      Caption         =   "Codigo Moneda :"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   19
      Top             =   1340
      Width           =   1335
   End
   Begin VB.Label Lbl1 
      Caption         =   "T./C. :"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   6
      Left            =   5380
      TabIndex        =   18
      Top             =   1340
      Width           =   495
   End
   Begin VB.Label Lbl1 
      Caption         =   "Fecha Emisión :"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   7
      Left            =   8600
      TabIndex        =   17
      Top             =   240
      Width           =   1455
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
      Left            =   5385
      TabIndex        =   16
      Tag             =   "Anexo Type"
      Top             =   240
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
      Left            =   7080
      TabIndex        =   15
      Tag             =   "Anexo Type"
      Top             =   240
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
      Left            =   5380
      TabIndex        =   14
      Tag             =   "Anexo"
      Top             =   780
      Width           =   780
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
      Left            =   120
      TabIndex        =   13
      Tag             =   "Anexo Type"
      Top             =   720
      Width           =   600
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
      Left            =   120
      TabIndex        =   12
      Tag             =   "Anexo Type"
      Top             =   240
      Width           =   600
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
      Left            =   1635
      TabIndex        =   11
      Tag             =   "Anexo Type"
      Top             =   240
      Width           =   840
   End
End
Attribute VB_Name = "frmShowRetencionManualAdicionar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String
Public Codigo             As String
Public DESCRIPCION        As String
Public TipoAdd            As String
Public sActionName        As String
Sub Busca_Moneda(Tipo As Integer)

    Dim oTipo As New frmBusqGeneral3

    Dim Rs    As New ADODB.Recordset

    Set oTipo.oParent = Me

    If Tipo = 1 Then
        oTipo.SQuery = "select Cod_Moneda as Codigo, Nom_Moneda as Descripcion , Flg_tipmondoc as TipoAdd from tg_moneda where Cod_moneda like '%" & Trim(txtCod_Moneda.Text) & "%'"
    Else
        oTipo.SQuery = "select Cod_Moneda as Codigo, Nom_moneda as Descripcion , Flg_tipmondoc as TipoAdd  from tg_moneda where Nom_Moneda like '%" & Trim(txtDes_Moneda.Text) & "%'"
    End If

    oTipo.Caption = "Buscar Moneda"
    oTipo.CARGAR_DATOS

    oTipo.gexLista.Columns("Codigo").Width = 900
    oTipo.gexLista.Columns("Descripcion").Width = 2500

    If oTipo.gexLista.RowCount > 1 Then
        oTipo.Show vbModal
    Else
        Codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
        DESCRIPCION = oTipo.gexLista.Value(oTipo.gexLista.Columns("Descripcion").Index)
    End If

    If Trim(Codigo) <> "" Then
        txtCod_Moneda.Text = Codigo
        txtDes_Moneda.Text = DESCRIPCION
    End If

    Unload oTipo
    Set oTipo = Nothing
    Set Rs = Nothing
End Sub


Private Function Grabar() As Boolean
    On Error GoTo errx
    
    Dim sSQL As String
    
    If Len(txtCod_TipAne) = 0 Then MsgBox "Ingrese el Tipo de Anexo..", vbExclamation, "Mensaje del Sistema": Exit Function
    If Len(txtCod_Anexo) = 0 Then MsgBox "Ingrese el Anexo..", vbExclamation, "Mensaje del Sistema": Exit Function
    
    If Len(txtCod_Moneda) = 0 Then MsgBox "Ingrese la Moneda..", vbExclamation, "Mensaje del Sistema": Exit Function
    If Len(TxtTipo_Cambio) = 0 Then MsgBox "Ingrese el Tipo de Cambio..", vbExclamation, "Mensaje del Sistema": Exit Function
                       
    sSQL = "FI_Man_Certificado_Pagos_Manual '$', '$', '$', '$', '$', '$', '$', '$', '$', $, '$', '$', $, '$', '$'"
    sSQL = VBsprintf(sSQL, "I", _
                          TxtNum_Corre_Certificado.Text, _
                          "RT", _
                          txtSer_Docum.Text, _
                          txtNum_Docum.Text, _
                          txtCod_TipAne, _
                          txtCod_Anexo, _
                          DpFec_EmiDoc.Value, _
                          txtCod_Moneda, _
                          TxtTipo_Cambio, _
                          txtGlosa, _
                          vusu, _
                          0, _
                          "N", _
                          "N")

    ExecuteSQL cCONNECT, sSQL
           
    Unload Me
    Exit Function
errx:
    errores err.Number
End Function


Private Sub DpFec_EmiDoc_Change()
    TxtTipo_Cambio.Text = FixNulos(DevuelveCampo("SELECT isnull(tipo_Venta,0) FROM CN_TIPOCAMBIO WHERE FECHA = '" & DpFec_EmiDoc.Value & "'", cCONNECT), vbDouble)

    If Val(TxtTipo_Cambio.Text) = 0 Then
        MsgBox "Tipo de Cambio Inexistente"
        DpFec_EmiDoc.SetFocus
        Exit Sub
    End If
End Sub

Private Sub Form_Load()
    On Error GoTo dprDepurar
        
    iLanguage = CInt(GetSetting("Visuales", "Settings", "Language", "1"))
      
    Exit Sub
dprDepurar:
    errores err.Number
    
End Sub

Private Sub Buscar()

'On Error GoTo dprDepurar
'
'Dim sSQl As String
'Dim oGroup As GridEX20.JSGroup
'Dim oFormat As JSFormatStyle
'
'sSQl = "Fi_Muestra_Certificado_Retencion_Manual '" & txtCod_TipAne.Text & "', '" & txtCod_Anexo.Text & "', '" & txtNum_AnoReg.Text & "', '" & txtNum_MesReg & "', '" & txtSer_Docum & "', '" & txtNum_Docum & "'"
'
'GridEX1.ClearFields
'
'Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sSQl, cCONNECT)
'
'GridEX1.BackColorRowGroup = &H80000005
'
'GridEX1.ColumnHeaderHeight = 500
'
'GridEX1.Columns("Nro Retención").Width = 1290
'
'GridEX1.Columns("F.Emisión").Width = 1200
'GridEX1.Columns("Ruc").Width = 1200
'GridEX1.Columns("Nombre").Width = 2500
'GridEX1.Columns("Año").Width = 600
'GridEX1.Columns("Mes").Width = 500
'GridEX1.Columns("Mon").Width = 500
'GridEX1.Columns("TC").Width = 800
'GridEX1.Columns("Importe").Width = 1200
'GridEX1.Columns("Glosa").Width = 2500
'
'GridEX1.Columns("Importe").Format = "###,###.00"
'
'GridEX1.ContinuousScroll = True
'
'Exit Sub
'Resume
'dprDepurar:
'errores err.Number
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

Case "GRABAR"
    Call Grabar
    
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

Private Sub txtCod_Moneda_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call Busca_Moneda(1)
        SendKeys "{TAB}"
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

        If Codigo <> "" Then
            txtCod_Anexo.Text = Codigo
            txtDes_Anexo.Text = DESCRIPCION
        Else
            txtCod_Anexo.Text = ""
            txtDes_Anexo.Text = ""
        End If

        Codigo = ""
        DESCRIPCION = ""
        txtCod_Moneda.SelStart = 0: txtCod_Moneda.SelLength = 50: txtCod_Moneda.SetFocus
    Else
        KeyAscii = Asc(UCase(Chr(KeyAscii)))
    End If
End Sub

Private Sub txtDes_Moneda_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        Busca_Moneda 2
        SendKeys "{TAB}"
    End If
End Sub

Private Sub txtGlosa_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub TxtImporteTotal_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 And Len(TxtImporteTotal) > 0 Then SendKeys "{TAB}"
End Sub

Private Sub txtNum_AnoReg_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 And Len(txtNum_AnoReg) = 4 Then SendKeys "{TAB}"
  If KeyAscii >= 48 And KeyAscii <= 57 _
    Or KeyAscii = 8 Or KeyAscii = 13 Then Else KeyAscii = 0
End Sub

Private Sub txtNum_Docum_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 And Len(txtNum_Docum) > 0 Then txtNum_Docum.Text = String(7 - Len(txtNum_Docum), "0") + txtNum_Docum.Text: SendKeys "{TAB}"
  If KeyAscii >= 48 And KeyAscii <= 57 _
    Or KeyAscii = 8 Or KeyAscii = 13 Then Else KeyAscii = 0
End Sub

Private Sub txtNum_MesReg_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 And Len(txtNum_MesReg) = 2 Then SendKeys "{TAB}"
  If KeyAscii >= 48 And KeyAscii <= 57 _
    Or KeyAscii = 8 Or KeyAscii = 13 Then Else KeyAscii = 0
End Sub

Private Sub txtSer_Docum_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 And Len(txtSer_Docum) > 0 Then txtSer_Docum.Text = String(3 - Len(txtSer_Docum), "0") + txtSer_Docum.Text: SendKeys "{TAB}"
  If KeyAscii >= 48 And KeyAscii <= 57 _
    Or KeyAscii = 8 Or KeyAscii = 13 Then Else KeyAscii = 0
End Sub

Private Sub txtTipo_Cambio_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 And Len(TxtTipo_Cambio.Text) > 0 Then SendKeys "{TAB}"
End Sub
