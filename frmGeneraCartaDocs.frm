VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{144A86C7-1AF0-44BA-9AA8-AF3AAF6043B8}#1.0#0"; "NumBox.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmGeneraCartaDocs 
   ClientHeight    =   3525
   ClientLeft      =   315
   ClientTop       =   1335
   ClientWidth     =   9600
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   3525
   ScaleWidth      =   9600
   Begin VB.Frame frDocs 
      Caption         =   "<"
      ForeColor       =   &H8000000D&
      Height          =   6855
      Left            =   0
      TabIndex        =   17
      Top             =   4080
      Visible         =   0   'False
      Width           =   9585
      Begin VB.Frame Frame3 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000D&
         Height          =   675
         Left            =   0
         TabIndex        =   20
         Top             =   0
         Width           =   9555
         Begin VB.TextBox txtNumeroPendiente 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   960
            TabIndex        =   5
            Text            =   "0"
            Top             =   240
            Width           =   1245
         End
         Begin FunctionsButtons.FunctButt fncBuscar 
            Height          =   375
            Left            =   6840
            TabIndex        =   12
            Top             =   180
            Width           =   2460
            _ExtentX        =   4339
            _ExtentY        =   661
            Custom          =   $"frmGeneraCartaDocs.frx":0000
            Orientacion     =   0
            Style           =   0
            Language        =   0
            TypeImageList   =   0
            ControlWidth    =   1155
            ControlHeigth   =   350
            ControlSeparator=   110
         End
         Begin VB.Label Label1 
            Caption         =   "Numero :"
            Height          =   255
            Left            =   240
            TabIndex        =   25
            Top             =   270
            Width           =   675
         End
      End
      Begin VB.TextBox TxtMonto2 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000D&
         Height          =   285
         Left            =   7830
         Locked          =   -1  'True
         TabIndex        =   19
         Text            =   "0.00"
         Top             =   6465
         Width           =   1455
      End
      Begin VB.TextBox TxtMonto1 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000D&
         Height          =   315
         Left            =   7830
         Locked          =   -1  'True
         TabIndex        =   18
         Text            =   "0.00"
         Top             =   3420
         Width           =   1455
      End
      Begin VB.CommandButton CmdNext 
         BackColor       =   &H8000000D&
         Caption         =   ">"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   465
         Left            =   2835
         TabIndex        =   8
         Top             =   3330
         Width           =   675
      End
      Begin VB.CommandButton CmdNextAll 
         BackColor       =   &H8000000D&
         Caption         =   ">>"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   465
         Left            =   3555
         TabIndex        =   9
         Top             =   3330
         Width           =   675
      End
      Begin VB.CommandButton CmdBack 
         BackColor       =   &H8000000D&
         Caption         =   "<"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   465
         Left            =   4635
         TabIndex        =   10
         Top             =   3330
         Width           =   675
      End
      Begin VB.CommandButton cmdBackAll 
         BackColor       =   &H8000000D&
         Caption         =   "<<"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   465
         Left            =   5355
         TabIndex        =   11
         Top             =   3330
         Width           =   675
      End
      Begin VB.TextBox txtNumeroxCancelar 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   885
         TabIndex        =   7
         Text            =   "0"
         Top             =   3420
         Width           =   1245
      End
      Begin GridEX20.GridEX gexGrid2 
         Height          =   2475
         Left            =   120
         TabIndex        =   21
         Top             =   3900
         Width           =   9165
         _ExtentX        =   16166
         _ExtentY        =   4366
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         RecordNavigator =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         MethodHoldFields=   -1  'True
         AllowEdit       =   0   'False
         BorderStyle     =   3
         GroupByBoxVisible=   0   'False
         RowHeaders      =   -1  'True
         BackColorBkg    =   -2147483628
         ColumnHeaderHeight=   285
         IntProp1        =   0
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmGeneraCartaDocs.frx":008D
         FormatStyle(2)  =   "frmGeneraCartaDocs.frx":01C5
         FormatStyle(3)  =   "frmGeneraCartaDocs.frx":0275
         FormatStyle(4)  =   "frmGeneraCartaDocs.frx":0329
         FormatStyle(5)  =   "frmGeneraCartaDocs.frx":0401
         FormatStyle(6)  =   "frmGeneraCartaDocs.frx":04B9
         ImageCount      =   0
         PrinterProperties=   "frmGeneraCartaDocs.frx":0599
      End
      Begin GridEX20.GridEX gexGrid1 
         Height          =   2475
         Left            =   120
         TabIndex        =   6
         Top             =   720
         Width           =   9165
         _ExtentX        =   16166
         _ExtentY        =   4366
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         RecordNavigator =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         MethodHoldFields=   -1  'True
         AllowEdit       =   0   'False
         BorderStyle     =   3
         GroupByBoxVisible=   0   'False
         RowHeaders      =   -1  'True
         BackColorBkg    =   -2147483628
         ColumnHeaderHeight=   285
         IntProp1        =   0
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmGeneraCartaDocs.frx":0771
         FormatStyle(2)  =   "frmGeneraCartaDocs.frx":08A9
         FormatStyle(3)  =   "frmGeneraCartaDocs.frx":0959
         FormatStyle(4)  =   "frmGeneraCartaDocs.frx":0A0D
         FormatStyle(5)  =   "frmGeneraCartaDocs.frx":0AE5
         FormatStyle(6)  =   "frmGeneraCartaDocs.frx":0B9D
         ImageCount      =   0
         PrinterProperties=   "frmGeneraCartaDocs.frx":0C7D
      End
      Begin VB.Label Label17 
         AutoSize        =   -1  'True
         Caption         =   "Total :"
         Height          =   195
         Left            =   7230
         TabIndex        =   24
         Top             =   3435
         Width           =   450
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Total :"
         Height          =   195
         Left            =   7110
         TabIndex        =   23
         Top             =   6480
         Width           =   450
      End
      Begin VB.Label Label2 
         Caption         =   "Numero :"
         Height          =   255
         Left            =   165
         TabIndex        =   22
         Top             =   3450
         Width           =   675
      End
   End
   Begin VB.Frame frCarta 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2775
      Left            =   120
      TabIndex        =   13
      Top             =   0
      Width           =   9135
      Begin VB.CommandButton cmdDoc 
         Caption         =   "&Documentos"
         Height          =   585
         Left            =   7800
         TabIndex        =   3
         Top             =   1680
         Width           =   1095
      End
      Begin VB.TextBox txtFacturas 
         Enabled         =   0   'False
         Height          =   585
         Left            =   1710
         MultiLine       =   -1  'True
         TabIndex        =   26
         Top             =   1680
         Width           =   6090
      End
      Begin VB.TextBox txtObservacion 
         Height          =   285
         Left            =   1680
         MaxLength       =   300
         TabIndex        =   2
         Top             =   1290
         Width           =   7185
      End
      Begin VB.TextBox txtDestinatario 
         Height          =   285
         Left            =   1680
         MaxLength       =   100
         TabIndex        =   1
         Top             =   840
         Width           =   7185
      End
      Begin NumBoxProject.NumBox txtFec_Operacion 
         Height          =   285
         Left            =   1680
         TabIndex        =   0
         Top             =   360
         Width           =   1395
         _ExtentX        =   2461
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
      Begin VB.Label Label4 
         Caption         =   "Documentos :"
         Height          =   225
         Left            =   240
         TabIndex        =   27
         Top             =   1740
         Width           =   1005
      End
      Begin VB.Label Label7 
         Caption         =   "Encargado :"
         Height          =   255
         Left            =   240
         TabIndex        =   16
         Top             =   1305
         Width           =   1335
      End
      Begin VB.Label Label14 
         Caption         =   "Destinatario :"
         Height          =   255
         Left            =   240
         TabIndex        =   15
         Top             =   855
         Width           =   1455
      End
      Begin VB.Label Label8 
         Caption         =   "Fecha Emisión :"
         Height          =   255
         Left            =   240
         TabIndex        =   14
         Top             =   375
         Width           =   1335
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt3 
      Height          =   510
      Left            =   3360
      TabIndex        =   4
      Top             =   2880
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmGeneraCartaDocs.frx":0E55
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmGeneraCartaDocs"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public intNum_Transaccion As Long
Dim RsGrid1 As ADODB.Recordset
Dim RsGrid2 As ADODB.Recordset


Private Sub CmdBack_Click()

    If gexGrid2.RowCount = 0 Then Exit Sub
    RsGrid1.AddNew
    RsGrid1.Fields("Num_Transaccion").Value = gexGrid2.Value(gexGrid1.Columns("Num_Transaccion").Index)
    RsGrid1.Fields("Anexo").Value = gexGrid2.Value(gexGrid1.Columns("Anexo").Index)
    RsGrid1.Fields("Nro_Doc").Value = gexGrid2.Value(gexGrid1.Columns("Nro_Doc").Index)
    RsGrid1.Fields("Fec_Vendoc").Value = gexGrid2.Value(gexGrid1.Columns("Fec_VenDoc").Index)
    RsGrid1.Fields("Importe").Value = gexGrid2.Value(gexGrid1.Columns("Importe").Index)
    
    RsGrid1.Update

    RsGrid2.MoveFirst
    Call BuscaCampo(RsGrid2, "Num_Transaccion", gexGrid2.Value(gexGrid2.Columns("Num_Transaccion").Index))

    RsGrid2.Delete

    Set gexGrid1.ADORecordset = RsGrid1
    ConfigurarGrid gexGrid1
    Set gexGrid2.ADORecordset = RsGrid2
    ConfigurarGrid gexGrid2

    If RsGrid1.RecordCount = 0 Then
        TxtMonto1.Text = "0.00"
    Else
        TxtMonto1 = CALCULA_MONTO_TOTAL(RsGrid1)
    End If

    If RsGrid2.RecordCount = 0 Then
        TxtMonto2.Text = "0.00"
    Else
        TxtMonto2 = CALCULA_MONTO_TOTAL(RsGrid2)
    End If
End Sub

Private Sub cmdBackAll_Click()
Dim I As Integer

    If gexGrid2.RowCount > 0 Then
        VB.Screen.MousePointer = 11
        gexGrid2.Redraw = False
        gexGrid1.Redraw = False
        gexGrid2.MoveFirst

        For I = 1 To gexGrid2.RowCount
            CmdBack_Click
        Next


        gexGrid2.Redraw = True
        gexGrid1.Redraw = True

        VB.Screen.MousePointer = 0
    End If
End Sub

Private Sub cmdDoc_Click()
  frCarta.Visible = False
  FunctButt3.Visible = False
  frDocs.Visible = True
  frDocs.Top = 0
  Me.Height = 7335
End Sub

Private Sub cmdNext_Click()

    If gexGrid1.RowCount = 0 Then Exit Sub
    
    RsGrid2.AddNew
    RsGrid2.Fields("Num_Transaccion").Value = gexGrid1.Value(gexGrid1.Columns("Num_Transaccion").Index)
    RsGrid2.Fields("Anexo").Value = gexGrid1.Value(gexGrid1.Columns("Anexo").Index)
    RsGrid2.Fields("Nro_Doc").Value = gexGrid1.Value(gexGrid1.Columns("Nro_Doc").Index)
    RsGrid2.Fields("Fec_VenDoc").Value = gexGrid1.Value(gexGrid1.Columns("Fec_VenDoc").Index)
    RsGrid2.Fields("Importe").Value = gexGrid1.Value(gexGrid1.Columns("Importe").Index)
    RsGrid2.Update

    RsGrid1.MoveFirst
    Call BuscaCampo(RsGrid1, "Nro_Doc", gexGrid1.Value(gexGrid1.Columns("Nro_Doc").Index))

    RsGrid1.Delete

    Set gexGrid1.ADORecordset = RsGrid1
    ConfigurarGrid gexGrid1
    Set gexGrid2.ADORecordset = RsGrid2
    ConfigurarGrid gexGrid2

    If RsGrid1.RecordCount = 0 Then
        TxtMonto1.Text = "0.00"
    Else
        TxtMonto1 = CALCULA_MONTO_TOTAL(RsGrid1)
    End If

    If RsGrid2.RecordCount = 0 Then
        TxtMonto2.Text = "0.00"
    Else
        TxtMonto2 = CALCULA_MONTO_TOTAL(RsGrid2)
    End If
End Sub


Private Sub CmdNextAll_Click()
  Dim I As Integer

  If gexGrid1.RowCount > 0 Then
      gexGrid2.Redraw = False
      gexGrid1.Redraw = False
      gexGrid1.MoveFirst

      For I = 1 To gexGrid1.RowCount
          cmdNext_Click
      Next


      gexGrid2.Redraw = True
      gexGrid1.Redraw = True

  End If
End Sub

Private Sub fncBuscar_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)

Select Case ActionName
  Case "BUSCAR"
    CARGA_DOCS_PENDIENTES
  Case "CERRAR"
    Resumen_Doc
    frCarta.Visible = True
    FunctButt3.Visible = True
    frDocs.Visible = False
    Me.Height = 3915
End Select

End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
On Error GoTo HandlerError

Select Case ActionName

Case Is = "ACEPTAR"
  If gexGrid2.RowCount = 0 Then
    MsgBox "Tiene que agregar algunos documentos", vbInformation, "AVISO"
    Exit Sub
  End If
  
  If MsgBox("Esta Seguro de Generar una Carta para este Movimiento", vbYesNo, "IMPORTANTE") = vbYes Then
     Grabar
     MsgBox "La Carta se ha Generado  Satisfactoriamente", vbInformation, "AVISO"
     Unload Me
  End If
Case Is = "CANCELAR"
      Unload Me
End Select

Exit Sub

Resume

HandlerError:
  errores err.Number
End Sub
Sub Grabar()

Dim strSql As String, Rs As Recordset, IntNum_Carta As Integer

gexGrid2.MoveFirst

strSql = "Fi_Genera_Carta_Mov_Bancario '" & gexGrid2.Value(gexGrid2.Columns("Num_Transaccion").Index) & "','" & txtFec_Operacion.Text & "','" & txtDestinatario & "','" & txtObservacion & "','','','" & vusu & "'"

Set Rs = CargarRecordSetDesconectado(strSql, cCONNECT)
If (Rs.BOF And Rs.EOF) Then
  Exit Sub
End If

IntNum_Carta = Rs!Num_Carta

gexGrid2.MoveFirst

For I = 1 To gexGrid2.RowCount
  strSql = "Fi_Up_Num_Carta_Movimientos " & gexGrid2.Value(gexGrid2.Columns("Num_Transaccion").Index) & "," & IntNum_Carta
  ExecuteCommandSQL cCONNECT, strSql
  gexGrid2.MoveNext
Next

End Sub
Private Sub txtDestinatario_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtFec_Operacion_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtNumeroPendiente_Change()
  Call gexGrid1.Find(gexGrid1.Columns("Nro_Doc").Index, jgexContains, txtNumeroPendiente)
End Sub

Private Sub txtNumeroPendiente_KeyPress(KeyAscii As Integer)
If gexGrid1.RowCount > 0 And KeyAscii = 13 Then
  If Not gexGrid1.Find(gexGrid1.Columns("Nro_Doc").Index, jgexContains, txtNumeroPendiente) Or txtNumeroPendiente = "" Then
    MsgBox "Documento no se encuentra en la Lista", vbInformation, "AVISO"
    Exit Sub
  End If
  Call cmdNext_Click
  txtNumeroPendiente = ""
End If
End Sub

Private Sub txtNumeroPendiente_KeyUp(KeyCode As Integer, Shift As Integer)
  If KeyCode = 40 Then
    gexGrid1.SetFocus
  End If
End Sub

Private Sub txtNumeroxCancelar_Change()
  Call gexGrid2.Find(gexGrid2.Columns("Nro_Doc").Index, jgexContains, txtNumeroxCancelar)
End Sub

Private Sub txtNumeroxCancelar_KeyPress(KeyAscii As Integer)
  If gexGrid2.RowCount > 0 And KeyAscii = 13 Then
    If Not gexGrid2.Find(gexGrid2.Columns("Nro_Doc").Index, jgexContains, txtNumeroxCancelar) Or txtNumeroxCancelar = "" Then
      MsgBox "Documento no se encuentra en la Lista", vbInformation, "AVISO"
      Exit Sub
    End If
    Call CmdBack_Click
    txtNumeroxCancelar = ""
  End If
End Sub

Private Sub txtObservacion_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Public Sub CARGA_DOCS_PENDIENTES()
On Error GoTo hand
Dim SQL As String

Set RsGrid1 = New ADODB.Recordset
RsGrid1.CursorLocation = adUseClient

SQL = "Fi_Muestra_Letras_Pendientes_Cartas '" & intNum_Transaccion & "'"

Set RsGrid1 = CargarRecordSetDesconectado(SQL, cCONNECT)

Set gexGrid1.ADORecordset = RsGrid1
ConfigurarGrid gexGrid1

TxtMonto1 = 0
TxtMonto2 = 0
If RsGrid1.RecordCount Then

    TxtMonto1 = CALCULA_MONTO_TOTAL(RsGrid1)

    Set RsGrid2 = New ADODB.Recordset
    RsGrid2.CursorLocation = adUseClient
    Set RsGrid2.ActiveConnection = Nothing

    RsGrid2.Fields.Append RsGrid1.Fields("Num_Transaccion").Name, adInteger
    RsGrid2.Fields.Append RsGrid1.Fields("Anexo").Name, RsGrid1.Fields(1).Type, RsGrid1.Fields(1).DefinedSize
    RsGrid2.Fields.Append RsGrid1.Fields("Nro_Doc").Name, RsGrid1.Fields(2).Type, RsGrid1.Fields(2).DefinedSize
    RsGrid2.Fields.Append RsGrid1.Fields("Fec_VenDoc").Name, adDate
    RsGrid2.Fields.Append RsGrid1.Fields("Importe").Name, adDouble
    RsGrid2.Open

    Set gexGrid2.ADORecordset = RsGrid2
    ConfigurarGrid gexGrid2
End If

Exit Sub
Resume
hand:
ErrorHandler err, "CARGA_FACTURAS_PENDIENTES"
End Sub

Private Function CALCULA_MONTO_TOTAL(ByVal mRs As ADODB.Recordset) As String
Dim Monto As Double
Dim I As Integer
    Monto = 0
    mRs.MoveFirst
    For I = 1 To mRs.RecordCount
        Monto = Monto + mRs.Fields("Importe").Value
        mRs.MoveNext
    Next
CALCULA_MONTO_TOTAL = Format(Monto, "###,###.00")
End Function

Sub ConfigurarGrid(mGridEx As GridEx)
  mGridEx.Columns("Anexo").Width = 4845
  mGridEx.Columns("Nro_Doc").Width = 1500
  mGridEx.Columns("Fec_VenDoc").Width = 1080
  mGridEx.Columns("Importe").Width = 1140
  mGridEx.Columns("Num_Transaccion").Visible = False
  mGridEx.Columns("Importe").Format = "###,###.00"
End Sub

Sub Resumen_Doc()

Dim I As Integer
    
  txtFacturas = ""
  
  If gexGrid2.RowCount > 0 Then
  
    gexGrid2.MoveFirst
    For I = 1 To gexGrid2.RowCount
      txtFacturas = txtFacturas + " " + gexGrid2.Value(gexGrid2.Columns("Nro_Doc").Index)
      gexGrid2.MoveNext
    Next
    
  End If


End Sub

