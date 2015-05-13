VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmRegMovDetalleTransLet 
   ClientHeight    =   7575
   ClientLeft      =   1260
   ClientTop       =   1215
   ClientWidth     =   9600
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7575
   ScaleWidth      =   9600
   Begin VB.Frame frDocs 
      Caption         =   "<"
      ForeColor       =   &H8000000D&
      Height          =   6855
      Left            =   0
      TabIndex        =   10
      Top             =   0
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
         TabIndex        =   13
         Top             =   0
         Width           =   9555
         Begin VB.TextBox txtBanco_Origen_Des 
            Height          =   285
            Left            =   1455
            MaxLength       =   30
            TabIndex        =   1
            Top             =   240
            Width           =   3690
         End
         Begin VB.TextBox txtBanco_Origen_Cod 
            Height          =   285
            Left            =   720
            MaxLength       =   11
            TabIndex        =   0
            Top             =   240
            Width           =   600
         End
         Begin VB.TextBox txtNumeroPendiente 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   6720
            TabIndex        =   2
            Text            =   "0"
            Top             =   240
            Width           =   1245
         End
         Begin VB.Label Label26 
            AutoSize        =   -1  'True
            Caption         =   "Banco :"
            Height          =   195
            Left            =   120
            TabIndex        =   19
            Top             =   285
            Width           =   555
         End
         Begin VB.Label Label1 
            Caption         =   "Numero :"
            Height          =   255
            Left            =   6000
            TabIndex        =   18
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
         TabIndex        =   12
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
         TabIndex        =   11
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
         TabIndex        =   4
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
         TabIndex        =   5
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
         TabIndex        =   6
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
         TabIndex        =   7
         Top             =   3330
         Width           =   675
      End
      Begin VB.TextBox txtNumeroxCancelar 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   885
         TabIndex        =   3
         Text            =   "0"
         Top             =   3420
         Width           =   1245
      End
      Begin GridEX20.GridEX gexGrid2 
         Height          =   2475
         Left            =   120
         TabIndex        =   14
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
         FormatStyle(1)  =   "frmRegMovDetalleTransLet.frx":0000
         FormatStyle(2)  =   "frmRegMovDetalleTransLet.frx":0138
         FormatStyle(3)  =   "frmRegMovDetalleTransLet.frx":01E8
         FormatStyle(4)  =   "frmRegMovDetalleTransLet.frx":029C
         FormatStyle(5)  =   "frmRegMovDetalleTransLet.frx":0374
         FormatStyle(6)  =   "frmRegMovDetalleTransLet.frx":042C
         ImageCount      =   0
         PrinterProperties=   "frmRegMovDetalleTransLet.frx":050C
      End
      Begin GridEX20.GridEX gexGrid1 
         Height          =   2475
         Left            =   120
         TabIndex        =   9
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
         FormatStyle(1)  =   "frmRegMovDetalleTransLet.frx":06E4
         FormatStyle(2)  =   "frmRegMovDetalleTransLet.frx":081C
         FormatStyle(3)  =   "frmRegMovDetalleTransLet.frx":08CC
         FormatStyle(4)  =   "frmRegMovDetalleTransLet.frx":0980
         FormatStyle(5)  =   "frmRegMovDetalleTransLet.frx":0A58
         FormatStyle(6)  =   "frmRegMovDetalleTransLet.frx":0B10
         ImageCount      =   0
         PrinterProperties=   "frmRegMovDetalleTransLet.frx":0BF0
      End
      Begin VB.Label Label17 
         AutoSize        =   -1  'True
         Caption         =   "Total :"
         Height          =   195
         Left            =   7230
         TabIndex        =   17
         Top             =   3435
         Width           =   450
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Total :"
         Height          =   195
         Left            =   7110
         TabIndex        =   16
         Top             =   6480
         Width           =   450
      End
      Begin VB.Label Label2 
         Caption         =   "Numero :"
         Height          =   255
         Left            =   165
         TabIndex        =   15
         Top             =   3450
         Width           =   675
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt3 
      Height          =   510
      Left            =   3720
      TabIndex        =   8
      Top             =   6960
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   "0~0~ACEPTAR~True~True~&Aceptar~0~0~1~~0~False~False~&Aceptar~~1~0~CANCELAR~True~True~&Cancelar~0~0~2~~0~False~False~&Cancelar~"
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmRegMovDetalleTransLet"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public intNum_Transaccion As Long
Public Codigo As String, DESCRIPCION As String
Dim RsGrid1 As ADODB.Recordset
Dim RsGrid2 As ADODB.Recordset


Private Sub CmdBack_Click()

    If gexGrid2.RowCount = 0 Then Exit Sub
    RsGrid1.AddNew
    RsGrid1.Fields("Letra").Value = gexGrid2.Value(gexGrid1.Columns("Letra").Index)
    RsGrid1.Fields("Cliente").Value = gexGrid2.Value(gexGrid1.Columns("Cliente").Index)
    RsGrid1.Fields("Fec_Vendoc").Value = gexGrid2.Value(gexGrid1.Columns("Fec_VenDoc").Index)
    RsGrid1.Fields("Moneda").Value = gexGrid2.Value(gexGrid1.Columns("Moneda").Index)
    RsGrid1.Fields("Importe").Value = gexGrid2.Value(gexGrid1.Columns("Importe").Index)
    RsGrid1.Fields("Num_Corre").Value = gexGrid2.Value(gexGrid1.Columns("Num_Corre").Index)
    
    RsGrid1.Update

    RsGrid2.MoveFirst
    Call BuscaCampo(RsGrid2, "Letra", gexGrid2.Value(gexGrid2.Columns("Letra").Index))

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
Dim i As Integer

    If gexGrid2.RowCount > 0 Then
        VB.Screen.MousePointer = 11
        gexGrid2.Redraw = False
        gexGrid1.Redraw = False
        gexGrid2.MoveFirst

        For i = 1 To gexGrid2.RowCount
            CmdBack_Click
        Next


        gexGrid2.Redraw = True
        gexGrid1.Redraw = True

        VB.Screen.MousePointer = 0
    End If
End Sub

Private Sub cmdNext_Click()

    If gexGrid1.RowCount = 0 Then Exit Sub
    
    RsGrid2.AddNew
    RsGrid2.Fields("Letra").Value = gexGrid1.Value(gexGrid1.Columns("Letra").Index)
    RsGrid2.Fields("Cliente").Value = gexGrid1.Value(gexGrid1.Columns("Cliente").Index)
    RsGrid2.Fields("Fec_VenDoc").Value = gexGrid1.Value(gexGrid1.Columns("Fec_VenDoc").Index)
    RsGrid2.Fields("Moneda").Value = gexGrid1.Value(gexGrid1.Columns("Moneda").Index)
    RsGrid2.Fields("Importe").Value = gexGrid1.Value(gexGrid1.Columns("Importe").Index)
    RsGrid2.Fields("Num_Corre").Value = gexGrid1.Value(gexGrid1.Columns("Num_Corre").Index)
    RsGrid2.Update

    RsGrid1.MoveFirst
    Call BuscaCampo(RsGrid1, "Letra", gexGrid1.Value(gexGrid1.Columns("Letra").Index))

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
  Dim i As Integer

  If gexGrid1.RowCount > 0 Then
      gexGrid2.Redraw = False
      gexGrid1.Redraw = False
      gexGrid1.MoveFirst

      For i = 1 To gexGrid1.RowCount
          cmdNext_Click
      Next


      gexGrid2.Redraw = True
      gexGrid1.Redraw = True

  End If
End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
On Error GoTo HandlerError

Select Case ActionName

Case Is = "ACEPTAR"
  If gexGrid2.RowCount = 0 Then
    MsgBox "Tiene que agregar algunos documentos", vbInformation, "AVISO"
    Exit Sub
  End If
  
  If MsgBox("Esta Seguro de Agregar estas letras a la Planilla", vbYesNo, "IMPORTANTE") = vbYes Then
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

Dim strSQL As String, Rs As Recordset, IntNum_Carta As Integer

For i = 1 To gexGrid2.RowCount
  strSQL = "Fi_Genera_Ingreso_Letra " & intNum_Transaccion & ",'" & _
  gexGrid2.Value(gexGrid2.Columns("Num_Corre").Index) & "'," & _
  gexGrid2.Value(gexGrid2.Columns("Importe").Index) & ",'" & vusu & _
  "', '" & sAnoPeriodoContableVigente & "'"
  ExecuteCommandSQL cCONNECT, strSQL
  gexGrid2.MoveNext
Next

End Sub

Private Sub txtBanco_Origen_Cod_GotFocus()
 SendKeys "{HOME}+{END}"
End Sub

Private Sub txtBanco_Origen_Cod_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    Call Busca_Opcion("Cod_Banco", "Nom_Banco", " TG_Banco Where Flg_Operativo = '*' and ", txtBanco_Origen_Cod, txtBanco_Origen_Des, 1, Me)
    CARGA_DOCS_PENDIENTES
  End If
End Sub

Private Sub txtBanco_Origen_Des_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    Call Busca_Opcion("Cod_Banco", "Nom_Banco", " TG_Banco Where Flg_Operativo = '*' and ", txtBanco_Origen_Cod, txtBanco_Origen_Des, 1, Me)
    CARGA_DOCS_PENDIENTES
  End If
End Sub

Private Sub txtNumeroPendiente_Change()
  Call gexGrid1.Find(gexGrid1.Columns("Letra").Index, jgexContains, txtNumeroPendiente)
End Sub

Private Sub txtNumeroPendiente_KeyPress(KeyAscii As Integer)
If gexGrid1.RowCount > 0 And KeyAscii = 13 Then
  If Not gexGrid1.Find(gexGrid1.Columns("Letra").Index, jgexContains, txtNumeroPendiente) Or txtNumeroPendiente = "" Then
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
  Call gexGrid2.Find(gexGrid2.Columns("Letra").Index, jgexContains, txtNumeroxCancelar)
End Sub

Private Sub txtNumeroxCancelar_KeyPress(KeyAscii As Integer)
  If gexGrid2.RowCount > 0 And KeyAscii = 13 Then
    If Not gexGrid2.Find(gexGrid2.Columns("Letra").Index, jgexContains, txtNumeroxCancelar) Or txtNumeroxCancelar = "" Then
      MsgBox "Documento no se encuentra en la Lista", vbInformation, "AVISO"
      Exit Sub
    End If
    Call CmdBack_Click
    txtNumeroxCancelar = ""
  End If
End Sub

Public Sub CARGA_DOCS_PENDIENTES()


On Error GoTo hand
Dim SQL As String

Set RsGrid1 = New ADODB.Recordset
RsGrid1.CursorLocation = adUseClient

SQL = "Fi_Muestra_Letras_Planilla_Cartas '" & txtBanco_Origen_Cod & "'"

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

    RsGrid2.Fields.Append RsGrid1.Fields("Letra").Name, RsGrid1.Fields(0).Type, RsGrid1.Fields(0).DefinedSize
    RsGrid2.Fields.Append RsGrid1.Fields("Cliente").Name, RsGrid1.Fields(1).Type, RsGrid1.Fields(1).DefinedSize
    RsGrid2.Fields.Append RsGrid1.Fields("Fec_VenDoc").Name, adDate
    RsGrid2.Fields.Append RsGrid1.Fields("Moneda").Name, RsGrid1.Fields(3).Type, RsGrid1.Fields(3).DefinedSize
    RsGrid2.Fields.Append RsGrid1.Fields("Importe").Name, adDouble
    RsGrid2.Fields.Append RsGrid1.Fields("Num_Corre").Name, RsGrid1.Fields(5).Type, RsGrid1.Fields(5).DefinedSize
    RsGrid2.Open

    Set gexGrid2.ADORecordset = RsGrid2
    ConfigurarGrid gexGrid2
End If

Exit Sub
Resume
hand:
ErrorHandler err, "CARGA_FACTURAS_PENDIENTES"
End Sub

Private Function CALCULA_MONTO_TOTAL(ByVal MRS As ADODB.Recordset) As String
Dim Monto As Double
Dim i As Integer
    Monto = 0
    MRS.MoveFirst
    For i = 1 To MRS.RecordCount
        Monto = Monto + MRS.Fields("Importe").Value
        MRS.MoveNext
    Next
CALCULA_MONTO_TOTAL = Format(Monto, "###,###.00")
End Function

Sub ConfigurarGrid(mGridEx As GridEx)
  mGridEx.Columns("Letra").Width = 1500
  mGridEx.Columns("Cliente").Width = 4095
  mGridEx.Columns("Fec_VenDoc").Width = 1080
  mGridEx.Columns("Moneda").Width = 720
  mGridEx.Columns("Importe").Width = 1140
  mGridEx.Columns("Importe").Format = "###,###.00"
  mGridEx.Columns("Num_Corre").Visible = False
End Sub



