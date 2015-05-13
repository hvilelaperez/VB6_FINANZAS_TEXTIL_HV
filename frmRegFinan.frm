VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmRegFinan 
   BackColor       =   &H00004000&
   Caption         =   "Registro de Financiamientos"
   ClientHeight    =   8730
   ClientLeft      =   300
   ClientTop       =   1020
   ClientWidth     =   14235
   Icon            =   "frmRegFinan.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8730
   ScaleWidth      =   14235
   Begin VB.Frame FraBuscar 
      Caption         =   "Argumentos de Registro"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1485
      Left            =   0
      TabIndex        =   13
      Top             =   120
      Width           =   14160
      Begin VB.OptionButton optDocEspe 
         Caption         =   "&Documento Especifico"
         Height          =   375
         Left            =   3960
         TabIndex        =   2
         Top             =   240
         Width           =   1935
      End
      Begin VB.OptionButton optCancelados 
         Caption         =   "&Cancelados"
         Height          =   375
         Left            =   2520
         TabIndex        =   3
         Top             =   240
         Width           =   1215
      End
      Begin VB.OptionButton optPendientes 
         Caption         =   "&Pendientes"
         Height          =   375
         Left            =   1200
         TabIndex        =   1
         Top             =   240
         Width           =   1095
      End
      Begin VB.OptionButton optBanco 
         Caption         =   "Banco"
         Height          =   375
         Left            =   240
         TabIndex        =   0
         Top             =   240
         Value           =   -1  'True
         Width           =   855
      End
      Begin MSComCtl2.DTPicker txtFec_Ini 
         Height          =   315
         Left            =   8790
         TabIndex        =   21
         Top             =   600
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   23920641
         CurrentDate     =   37543
      End
      Begin MSComCtl2.DTPicker txtFec_Fin 
         Height          =   315
         Left            =   8790
         TabIndex        =   22
         Top             =   1080
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   23920641
         CurrentDate     =   37543
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   12240
         TabIndex        =   10
         Top             =   480
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   900
         Custom          =   "0~0~BUSCAR~True~True~&Buscar~0~0~1~~0~False~False~&Buscar~"
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Frame frBanco 
         Height          =   855
         Left            =   120
         TabIndex        =   14
         Top             =   600
         Width           =   7455
         Begin VB.TextBox txtBanco_Des 
            BackColor       =   &H80000014&
            Height          =   285
            Left            =   3120
            MaxLength       =   30
            TabIndex        =   5
            Top             =   315
            Width           =   4050
         End
         Begin VB.TextBox txtBanco_Cod 
            BackColor       =   &H00FFFFFF&
            Height          =   285
            Left            =   960
            MaxLength       =   11
            TabIndex        =   4
            Top             =   315
            Width           =   1200
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Nombre :"
            Height          =   195
            Left            =   2280
            TabIndex        =   20
            Top             =   360
            Width           =   645
         End
         Begin VB.Label Label4 
            Caption         =   "Codigo:"
            Height          =   255
            Left            =   240
            TabIndex        =   15
            Top             =   330
            Width           =   735
         End
      End
      Begin VB.Frame frNroDoc 
         Height          =   855
         Left            =   120
         TabIndex        =   16
         Top             =   600
         Visible         =   0   'False
         Width           =   7455
         Begin VB.TextBox txtDes_TipDoc 
            Height          =   285
            Left            =   1680
            TabIndex        =   7
            Top             =   375
            Width           =   1905
         End
         Begin VB.TextBox txtCod_TipDoc 
            Height          =   285
            Left            =   1080
            MaxLength       =   4
            TabIndex        =   6
            Top             =   375
            Width           =   480
         End
         Begin VB.TextBox txtSer_Docum 
            BackColor       =   &H80000014&
            Height          =   285
            Left            =   4200
            MaxLength       =   3
            TabIndex        =   8
            Top             =   375
            Width           =   540
         End
         Begin VB.TextBox txtNum_Docum 
            BackColor       =   &H80000014&
            Height          =   285
            Left            =   5520
            TabIndex        =   9
            Top             =   375
            Width           =   1800
         End
         Begin VB.Label Label12 
            Caption         =   "Serie :"
            Height          =   255
            Left            =   3720
            TabIndex        =   19
            Top             =   390
            Width           =   495
         End
         Begin VB.Label Label3 
            Caption         =   "Número :"
            Height          =   195
            Left            =   4800
            TabIndex        =   18
            Tag             =   "Number"
            Top             =   420
            Width           =   645
         End
         Begin VB.Label Label5 
            Caption         =   "Tipo Doc :"
            Height          =   255
            Left            =   240
            TabIndex        =   17
            Top             =   390
            Width           =   855
         End
      End
      Begin VB.Label Label2 
         Caption         =   "Hasta :"
         Height          =   255
         Left            =   8040
         TabIndex        =   24
         Top             =   1110
         Width           =   615
      End
      Begin VB.Label Label1 
         Caption         =   "Desde :"
         Height          =   255
         Left            =   8040
         TabIndex        =   23
         Top             =   630
         Width           =   615
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   675
      Left            =   240
      TabIndex        =   12
      Top             =   8040
      Width           =   13650
      _ExtentX        =   24077
      _ExtentY        =   1191
      Custom          =   $"frmRegFinan.frx":030A
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1200
      ControlHeigth   =   650
      ControlSeparator=   40
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   6300
      Left            =   60
      TabIndex        =   11
      TabStop         =   0   'False
      Top             =   1680
      Width           =   14040
      _ExtentX        =   24765
      _ExtentY        =   11113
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
      RowHeaders      =   -1  'True
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmRegFinan.frx":0670
      Column(2)       =   "frmRegFinan.frx":0738
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmRegFinan.frx":07DC
      FormatStyle(2)  =   "frmRegFinan.frx":0914
      FormatStyle(3)  =   "frmRegFinan.frx":09C4
      FormatStyle(4)  =   "frmRegFinan.frx":0A78
      FormatStyle(5)  =   "frmRegFinan.frx":0B50
      FormatStyle(6)  =   "frmRegFinan.frx":0C08
      FormatStyle(7)  =   "frmRegFinan.frx":0CE8
      FormatStyle(8)  =   "frmRegFinan.frx":0D94
      ImageCount      =   0
      PrinterProperties=   "frmRegFinan.frx":0E44
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   6435
      Top             =   9105
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmRegFinan"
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
Dim strOpcion As String
Public Codigo As String, Descripcion As String, strCod_Anxo_Banco As String
Dim lvSW As Boolean
Dim sFlg_Solicita_Num_Docum_Asociado    As String

Private Sub Form_Load()
  
  lvSW = True
  txtFec_Ini.Value = Date
  txtFec_Fin.Value = Date

  txtFec_Ini.Value = Null
  txtFec_Fin.Value = Null

  
 FunctButt1.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name) & "/SALIR"
  
  strOpcion = "C"
  
  iLanguage = CInt(GetSetting("Visuales", "Settings", "Language", "1"))
  
  sFlg_Solicita_Num_Docum_Asociado = DevuelveCampo("SELECT ISNULL(Flg_Solicita_Num_Docum_Asociado,'N') FROM FI_CONTROL ", cCONNECT)
 

End Sub

Sub Buscar()

On Error GoTo dprDepurar

Dim ssql As String
Dim oGroup As GridEX20.JSGroup
Dim oFormat As JSFormatStyle
Dim strFec_Ini As String, strFec_Fin As String, strStatus As String
Dim fmtCon As JSFmtCondition

If optPendientes Then
  strStatus = "P"
ElseIf optCancelados Then
  strStatus = "C"
Else
  strStatus = ""
End If

If txtFec_Ini <> "null" Then
  strFec_Ini = "'" & txtFec_Ini & "'"
  strFec_Fin = "'" & txtFec_Fin & "'"
Else
  strFec_Ini = "Null"
  strFec_Fin = "Null"
End If

ssql = "Fi_Muestra_Fi_Docum 'P','" & strCod_Anxo_Banco & "','" & txtCod_TipDoc & "','" & txtSer_Docum & "','" & txtNum_Docum & "'," & strFec_Ini & "," & strFec_Fin & ",'" & strStatus & "'"

Set GridEx1.ADORecordset = CargarRecordSetDesconectado(ssql, cCONNECT)

GridEx1.ColumnHeaderHeight = 500

If optBanco Then GridEx1.Columns("Banco").Visible = False
GridEx1.Columns("Banco").Width = 2745
GridEx1.Columns("Carta").Width = 1140
GridEx1.Columns("Nro_Doc").Width = 1980
GridEx1.Columns("Nro_Doc").Caption = "Numero Documento"
GridEx1.Columns("Fec_EmiDoc").Width = 1050
GridEx1.Columns("Fec_EmiDoc").Caption = "Fecha Registro"
GridEx1.Columns("Fec_VenDoc").Width = 1050
GridEx1.Columns("Fec_VenDoc").Caption = "Fecha Vencimiento"
GridEx1.Columns("Fec_Cancelacion").Width = 1050
GridEx1.Columns("Fec_Cancelacion").Caption = "Fecha Cancelacion"
GridEx1.Columns("Cod_Moneda").Width = 800
GridEx1.Columns("Cod_Moneda").Caption = "Moneda"
GridEx1.Columns("Importe_Total").Width = 1200
GridEx1.Columns("Importe").Caption = "Importe Base"
GridEx1.Columns("Importe").Format = "###,###.00"
GridEx1.Columns("Importe_Base").Caption = "Importe Base"
GridEx1.Columns("Importe_Base").Format = "###,###.00"
GridEx1.Columns("Importe_Programado").Caption = "Importe Programado"
GridEx1.Columns("Importe_Programado").Format = "###,###.00"
GridEx1.Columns("Importe_Total").Caption = "Importe Total"
GridEx1.Columns("Importe_Total").Format = "###,###.00"
GridEx1.Columns("Importe_Cancelado").Width = 1200
GridEx1.Columns("Importe_Cancelado").Caption = "Importe Cancelado"
GridEx1.Columns("Importe_Cancelado").Format = "###,###.00"
GridEx1.Columns("Importe_Programado").Width = 1200
GridEx1.Columns("Importe_Programado").Caption = "Importe Programado"
GridEx1.Columns("Importe_Programado").Format = "###,###.00"
GridEx1.Columns("Saldo").Width = 1200
GridEx1.Columns("Saldo").Format = "###,###.00"
GridEx1.Columns("Importe_Cobrado").Width = 1200
GridEx1.Columns("Importe_Cobrado").Caption = "Importe Cobrado"
GridEx1.Columns("Importe_Cobrado").Visible = False
GridEx1.Columns("Importe_Cobrado").Format = "###,###.00"
GridEx1.Columns("Importe_Autorizado").Visible = False
GridEx1.Columns("Importe_Autorizado").Width = 1200
GridEx1.Columns("Importe_Autorizado").Caption = "Importe Autorizado"
GridEx1.Columns("Importe_Autorizado").Format = "###,###.00"
GridEx1.Columns("Fec_Ult_Pago").Width = 1050
GridEx1.Columns("Fec_Ult_Pago").Caption = "Fecha Ultimo Pago"
GridEx1.Columns("Fec_Ult_Pago").Visible = False
GridEx1.Columns("Fec_Ult_Cobro").Width = 1050
GridEx1.Columns("Fec_Ult_Cobro").Visible = False
GridEx1.Columns("Fec_Ult_Cobro").Caption = "Fecha Ultimo Cobro"
GridEx1.Columns("Num_Cuotas_Pago").Width = 700
GridEx1.Columns("Num_Cuotas_Pago").Caption = "Nro Cuotas Pago"
GridEx1.Columns("Num_Warrant").Width = 990
GridEx1.Columns("Num_Warrant").Caption = "Numero Warrant"
GridEx1.Columns("Fec_Prog_Desembolso").Width = 1050
GridEx1.Columns("Fec_Prog_Desembolso").Caption = "Fecha Desembolso"
GridEx1.Columns("Cliente").Width = 3600
GridEx1.Columns("Tasa_Financiamiento").Width = 1200
GridEx1.Columns("Tasa_Financiamiento").Caption = "Tasa Financiamiento"
GridEx1.Columns("Num_CartaCredito").Width = 1200
GridEx1.Columns("Num_CartaCredito").Caption = "Numero Cata Credito"
GridEx1.Columns("Nom_Moneda").Visible = False
GridEx1.Columns("Cod_TipDoc_Otros").Visible = False
GridEx1.Columns("Des_TipDoc_Otros").Visible = False
GridEx1.Columns("Cod_Anxo").Visible = False
GridEx1.Columns("Cod_Banco").Visible = False
GridEx1.Columns("Cod_TipAnex_Comercial").Visible = False
GridEx1.Columns("Cod_Anxo_Comercial").Visible = False
GridEx1.Columns("Num_Ruc").Visible = False
GridEx1.Columns("Num_Dias_Financiamiento").Width = 1200
GridEx1.Columns("Num_Dias_Financiamiento").Caption = "Num Dias Financiamiento"
GridEx1.Columns("Observacion").Width = 2900
GridEx1.Columns("Cod_Cliente").Visible = False
GridEx1.Columns("Num_Corre").Visible = False
GridEx1.Columns("Ser_Docum_Otros").Visible = False
GridEx1.Columns("Num_docum_Otros").Visible = False
GridEx1.Columns("Num_Carta").Visible = False
GridEx1.Columns("Sec_Cuenta_Banco").Visible = False
GridEx1.Columns("Fec_Carta").Visible = False
GridEx1.Columns("Destinatario").Visible = False
GridEx1.Columns("Parrafo1").Visible = False
GridEx1.Columns("Parrafo2").Visible = False
GridEx1.Columns("Parrafo3").Visible = False
GridEx1.Columns("cod_cuenta").Visible = False
GridEx1.Columns("Cod_Transaccion").Visible = False
GridEx1.Columns("Tipo_Cambio").Visible = False
GridEx1.Columns("Tipo_Cambio_Otros").Visible = False
GridEx1.Columns("Cod_Mat_Prima").Visible = False
GridEx1.Columns("Tipo_Interes").Visible = False
GridEx1.Columns("Porcentaje_Interes").Visible = False
GridEx1.Columns("Flg_Libor").Visible = False

Set fmtCon = GridEx1.FmtConditions.Add(GridEx1.Columns("Cod_TipDoc_Otros").Index, jgexEqual, "PR")
fmtCon.FormatStyle.ForeColor = &H8000&
Set fmtCon = GridEx1.FmtConditions.Add(GridEx1.Columns("Cod_TipDoc_Otros").Index, jgexEqual, "PE")
fmtCon.FormatStyle.ForeColor = &H8000&
Set fmtCon = GridEx1.FmtConditions.Add(GridEx1.Columns("Cod_TipDoc_Otros").Index, jgexEqual, "WA")
fmtCon.FormatStyle.ForeColor = &HFF0000
'GridEX1.ColumnHeaderHeight = 500

'GridEX1.FrozenColumns = 2


GridEx1.ContinuousScroll = True

Exit Sub
Resume
dprDepurar:

errores err.Number
  
End Sub

Private Sub Form_Unload(Cancel As Integer)
If Not oMDIParent Is Nothing Then oMDIParent.DropWindowList Me.Tag
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
On Error GoTo HandlerError

    Dim Msg As Variant
    
    Select Case ActionName
      
    Case "ADICIONAR"
      With frmRegFinanAdd
        .StrOption = "I"
        .frMain.Height = 5415
        .FunctButt1.Top = 5520
        .Height = 6615
        If sFlg_Solicita_Num_Docum_Asociado = "N" Then
            .txtNum_Docum_Asociado.Enabled = False
        End If
        
        .Show 1
        If .strNum_Corre <> "" Then
          optBanco.Value = True
          strCod_Anxo_Banco = .strCod_Anxo_Banco
          txtBanco_Cod = .strCod_Anxo
          txtBanco_Des = .strDes_Banco
          Buscar
          Call GridEx1.Find(GridEx1.Columns("Num_Corre").Index, jgexEqual, frmRegFinanAdd.strNum_Corre)
          
          If mid(GridEx1.Value(GridEx1.Columns("Cod_TipDoc_Otros").Index), 1, 2) <> "FT" Then
             Call FunctButt1_ActionClick(0, 0, "DETALLECUOTAS")
          Else
            Call FunctButt1_ActionClick(0, 0, "DETALLEPO")
          End If
          
        End If
      End With
      
    Case "MODIFICAR"

      If GridEx1.RowCount = 0 Then Exit Sub

      With frmRegFinanAdd
        .StrOption = "U"
        .Caption = "Modifica Financiamiento "
        Carga_Data
        .strNum_Corre = GridEx1.Value(GridEx1.Columns("Num_Corre").Index)
        .Show 1
         Buscar
         Call GridEx1.Find(GridEx1.Columns("Num_Corre").Index, jgexEqual, frmRegFinanAdd.strNum_Corre)
      End With
      
    Case "DETALLECUOTAS"
      If GridEx1.RowCount = 0 Then Exit Sub
      
      If GridEx1.Value(GridEx1.Columns("Num_Cuotas_Pago").Index) = 0 Then
         If mid(GridEx1.Value(GridEx1.Columns("Nro_Doc").Index), 1, 2) <> "FT" Then
            If MsgBox("Desea Autogenerar el Nro de Cuotas ", vbYesNo, "IMPORTANTE") = vbYes Then
               Load frmRegFinanGenCuotas
               With frmRegFinanGenCuotas
                 .strNum_Corre = GridEx1.Value(GridEx1.Columns("Num_Corre").Index)
                 .txtFec_Inicio.Text = GridEx1.Value(GridEx1.Columns("Fec_EmiDoc").Index)
                 .Show 1
               End With
             End If
         End If
      End If
      
      Load frmRegFinanDetalleCuotas
      With frmRegFinanDetalleCuotas
        .Caption = UCase(GridEx1.Value(GridEx1.Columns("Des_TipDoc_Otros").Index) & " Nro " & Trim(GridEx1.Value(GridEx1.Columns("Ser_Docum_Otros").Index) & "-" & GridEx1.Value(GridEx1.Columns("Num_Docum_Otros").Index)) & " Del Banco " & GridEx1.Value(GridEx1.Columns("Banco").Index))
        .Strsql = "Fi_Muestra_Detalle_Cuotas '" & GridEx1.Value(GridEx1.Columns("Num_Corre").Index) & "'"
        .Num_Corre = GridEx1.Value(GridEx1.Columns("Num_Corre").Index)
        .Buscar
        .Show 1
        Buscar
        Call GridEx1.Find(GridEx1.Columns("Num_Corre").Index, jgexEqual, .Num_Corre)
      End With
      
    Case "ELIMINAR"
        If GridEx1.RowCount = 0 Then Exit Sub
        If MsgBox("Esta Seguro de Eliminar esta Registro", vbYesNo, "IMPORTANTE") = vbYes Then
           ExecuteCommandSQL cCONNECT, "Fi_Up_Man_Fi_Docum 'D','" & GridEx1.Value(GridEx1.Columns("Num_Corre").Index) & "'"
           Buscar
        End If
    Case "DETALLEPAGOS"
    
      If GridEx1.RowCount = 0 Then Exit Sub

      With frmRegFinanDetallePago
        .Strsql = "Fi_Muestra_Docum_Pagos '" & GridEx1.Value(GridEx1.Columns("Num_Corre").Index) & "'"
        .Caption = UCase(GridEx1.Value(GridEx1.Columns("Des_TipDoc_Otros").Index) & " Nro " & Trim(GridEx1.Value(GridEx1.Columns("Ser_Docum_Otros").Index) & "-" & GridEx1.Value(GridEx1.Columns("Num_Docum_Otros").Index)) & " Del Banco " & GridEx1.Value(GridEx1.Columns("Banco").Index))
        .Buscar
        .Show 1
      End With

    Case "DETALLEPO"
      If GridEx1.RowCount = 0 Then Exit Sub
      
      Load frmRegFinanDetallePO
      With frmRegFinanDetallePO
        .Caption = UCase(GridEx1.Value(GridEx1.Columns("Des_TipDoc_Otros").Index) & " Nro " & Trim(GridEx1.Value(GridEx1.Columns("Ser_Docum_Otros").Index) & "-" & GridEx1.Value(GridEx1.Columns("Num_Docum_Otros").Index)) & " Del Banco " & GridEx1.Value(GridEx1.Columns("Banco").Index))
        .Strsql = "Fi_Up_Man_Docum_Cartas 'V','" & GridEx1.Value(GridEx1.Columns("Num_Corre").Index) & "'"
        .Num_Corre = GridEx1.Value(GridEx1.Columns("Num_Corre").Index)
        .Buscar
        .Show 1
        Buscar
        Call GridEx1.Find(GridEx1.Columns("Num_Corre").Index, jgexEqual, .Num_Corre)
      End With
    Case "IMPRIMIRCARTA"
      Imprime_Cartas
    Case "ASOCIA"
      If GridEx1.RowCount = 0 Then Exit Sub
      Load frmRegFinanDetalleAso
      With frmRegFinanDetalleAso
        .Caption = UCase(GridEx1.Value(GridEx1.Columns("Des_TipDoc_Otros").Index) & " Nro " & Trim(GridEx1.Value(GridEx1.Columns("Ser_Docum_Otros").Index) & "-" & GridEx1.Value(GridEx1.Columns("Num_Docum_Otros").Index)) & " Del Banco " & GridEx1.Value(GridEx1.Columns("Banco").Index))
        .Strsql = "Fi_Up_Man_Docum_Asociados 'V','" & GridEx1.Value(GridEx1.Columns("Num_Corre").Index) & "'"
        .Num_Corre = GridEx1.Value(GridEx1.Columns("Num_Corre").Index)
        .Buscar
        .Show 1
        Buscar
        Call GridEx1.Find(GridEx1.Columns("Num_Corre").Index, jgexEqual, .Num_Corre)
      End With
    Case "IMPFINAN"
      Reporte
    Case "PAGOSPROGRAMADO"
      Muestra_Pagos_Programados
    Case "SALIR"
      Unload Me
    End Select
Exit Sub
Resume
HandlerError:
  errores err.Number
End Sub

Sub Muestra_Pagos_Programados()
  If GridEx1.RowCount = 0 Then Exit Sub
  With frmMuestraGeneral
    .Strsql = "Fi_Muetra_Pagos_Programados '" & GridEx1.Value(GridEx1.Columns("Num_Corre").Index) & "'"
    .Buscar
    .GridEx1.Columns("Sec_Operacion").Width = 1260
    .GridEx1.Columns("Sec_Operacion").Caption = "Secuencia"
    .GridEx1.Columns("Fec_Operacion").Width = 1230
    .GridEx1.Columns("Fec_Operacion").Caption = "Fecha"
    .GridEx1.Columns("Nom_Banco_Origen").Width = 2925
    .GridEx1.Columns("Nom_Banco_Origen").Caption = "Banco"
    .GridEx1.Columns("Importe").Width = 1410
    .GridEx1.Columns("Importe").Format = "###,###.00"
    .Show
  End With
End Sub

Private Sub Imprime_Cartas()
On Error GoTo Errox
Dim ssql As String
Dim oo As Object
Dim Ruta As String

    
    If GridEx1.Value(GridEx1.Columns("Cod_Transaccion").Index) = "014" Then
        ssql = "Fi_Muestra_Info_Carta_Letras " & Val(GridEx1.Value(GridEx1.Columns("num_carta").Index))
    Else
        ssql = "Fi_Muestra_Info_Carta " & Val(GridEx1.Value(GridEx1.Columns("num_carta").Index))
    End If

    Ruta = vRuta & "\RptCartas.xlt"
    
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    
    oo.Run "Reporte", Val(GridEx1.Value(GridEx1.Columns("num_carta").Index)), ssql, cCONNECT
    Set oo = Nothing
    
    Exit Sub
Errox:
    errores err.Number
    GridEx1.Redraw = True
End Sub

Private Sub Reporte()

On Error GoTo Errox
Dim ssql As String
Dim oo As Object
Dim Ruta As String, strTitulo As String

If optBanco Then
  Ruta = vRuta & "\RptFinanciamientos.xlt"
  strTitulo = "FINANCIAMIENTOS DEL BANCO " & UCase(GridEx1.Value(GridEx1.Columns("Banco").Index))
ElseIf optPendientes Then
  Ruta = vRuta & "\RptFinanciamientosAll.XLT"
  strTitulo = "FINANCIAMIENTOS PENDIENTES"
ElseIf optCancelados Then
  Ruta = vRuta & "\RptFinanciamientosAll.XLT"
  strTitulo = "FINANCIAMIENTOS CANCELADOS"
ElseIf optDocEspe Then
  Ruta = vRuta & "\RptFinanciamientosAll.XLT"
  strTitulo = "FINANCIAMIENTOS "
End If

Set oo = CreateObject("excel.application")
oo.Workbooks.Open Ruta
oo.Visible = True
oo.DisplayAlerts = False

oo.Run "Reporte", GridEx1.ADORecordset, strTitulo
Set oo = Nothing

Exit Sub

Errox:
    errores err.Number
    GridEx1.Redraw = True
End Sub


Sub Carga_Data()

With frmRegFinanAdd
  .strNum_Corre = GridEx1.Value(GridEx1.Columns("Num_Corre").Index)
  .txtCod_TipDoc = GridEx1.Value(GridEx1.Columns("Cod_TipDoc_Otros").Index)
  .txtDes_TipDoc = GridEx1.Value(GridEx1.Columns("Des_TipDoc_Otros").Index)
  .txtSer_Docum = GridEx1.Value(GridEx1.Columns("Ser_Docum_Otros").Index)
  .txtNum_Docum = GridEx1.Value(GridEx1.Columns("Num_Docum_Otros").Index)
  .Cambio_FR
  .strCod_Anxo_Banco = GridEx1.Value(GridEx1.Columns("Cod_Anxo").Index)
  .txtBanco_Cod = GridEx1.Value(GridEx1.Columns("Cod_Banco").Index)
  .txtBanco_Des = GridEx1.Value(GridEx1.Columns("Banco").Index)
  .txtFec_Emi.Text = GridEx1.Value(GridEx1.Columns("Fec_EmiDoc").Index)
  .txtCod_Moneda = GridEx1.Value(GridEx1.Columns("Cod_Moneda").Index)
  .txtDes_Moneda = GridEx1.Value(GridEx1.Columns("Nom_Moneda").Index)
  .txtCod_TipAne = GridEx1.Value(GridEx1.Columns("Cod_TipAnex_Comercial").Index)
  .strCod_Anxo = GridEx1.Value(GridEx1.Columns("Cod_Anxo_Comercial").Index)
  .txtDes_TipAne = GridEx1.Value(GridEx1.Columns("Cliente").Index)
  .txtNum_Ruc = GridEx1.Value(GridEx1.Columns("Num_Ruc").Index)
  .txtFec_Prog.Text = IIf(IsNull(GridEx1.Value(GridEx1.Columns("Fec_Prog_Desembolso").Index)), "", GridEx1.Value(GridEx1.Columns("Fec_Prog_Desembolso").Index))
  .txtNro_Dias = GridEx1.Value(GridEx1.Columns("Num_Dias_Financiamiento").Index)
  .txtTipoInteres = GridEx1.Value(GridEx1.Columns("Tipo_Interes").Index)
  .txtPorc_Interes = GridEx1.Value(GridEx1.Columns("Porcentaje_Interes").Index)
  .chkLibor = IIf(GridEx1.Value(GridEx1.Columns("Flg_Libor").Index) = "S", 1, 0)
  .txTasa = GridEx1.Value(GridEx1.Columns("Tasa_Financiamiento").Index)
  .txtGlosa = GridEx1.Value(GridEx1.Columns("Observacion").Index)
  .txtCarta_Cod = GridEx1.Value(GridEx1.Columns("Cod_Cliente").Index)
  .txtCarta_Des = GridEx1.Value(GridEx1.Columns("Num_CartaCredito").Index)
  .txtWarrant = GridEx1.Value(GridEx1.Columns("Num_Warrant").Index)
  .txtImporte_Base.Text = Format(GridEx1.Value(GridEx1.Columns("Importe_Base").Index), "###,###.00")
  .txtImporte_Base.Enabled = False
  .txtDestinatario = GridEx1.Value(GridEx1.Columns("Destinatario").Index)
  .txtTipo_Cambio = GridEx1.Value(GridEx1.Columns("Tipo_Cambio").Index)
  .txtOtro_Tipo_Cambio = GridEx1.Value(GridEx1.Columns("Tipo_Cambio_Otros").Index)
  
  .txtNum_Docum_Asociado = RTrim(GridEx1.Value(GridEx1.Columns("Num_Docum_Asociado").Index))
  
  If sFlg_Solicita_Num_Docum_Asociado = "N" Then
     .txtNum_Docum_Asociado.Enabled = False
     .txtNum_Docum.Enabled = True
  Else
     .txtNum_Docum_Asociado.Enabled = True
     .txtNum_Docum.Enabled = False
  End If
  
  If GridEx1.Value(GridEx1.Columns("Tipo_Cambio").Index) <> 0 Then
    .txtFec_Emi.Enabled = False
    .txtTipo_Cambio.Enabled = False
    .txtOtro_Tipo_Cambio.Enabled = False
  End If
  
  .txtCuenta_Cod = GridEx1.Value(GridEx1.Columns("Sec_Cuenta_Banco").Index)
  .txtCuenta_Des = GridEx1.Value(GridEx1.Columns("cod_cuenta").Index)
  .txtObservacion = GridEx1.Value(GridEx1.Columns("Parrafo1").Index)
  .txtObservacion1 = GridEx1.Value(GridEx1.Columns("Parrafo2").Index)
  
  .Label3.Visible = True
  .Label13.Visible = True
  .Label17.Visible = True
  .Label8.Visible = True
  .Label16.Visible = True
  .txtFec_Prog.Visible = True
  .txtTipo_Cambio.Visible = True
  .txtOtro_Tipo_Cambio.Visible = True
  .txtCarta_Des.Visible = True
  .txtGlosa.Visible = True
  
  .txtCod_TipDoc.Enabled = False
  .txtDes_TipDoc.Enabled = False
  .txtCod_Moneda.Enabled = False
  .txtDes_Moneda.Enabled = False
  .txtBanco_Cod.Enabled = False
  .txtBanco_Des.Enabled = False
  
  If Trim(GridEx1.Value(GridEx1.Columns("Sec_Cuenta_Banco").Index)) <> "" Then
    .txtCuenta_Cod.Enabled = False
    .txtCuenta_Des.Enabled = False
  End If
  
End With

End Sub

Sub Limpiar()

  frBanco.Visible = False
  frNroDoc.Visible = False
  strCod_Anxo_Banco = ""
  txtBanco_Cod.Text = ""
  txtBanco_Des.Text = ""
  txtCod_TipDoc.Text = ""
  txtDes_TipDoc.Text = ""
  txtSer_Docum.Text = ""
  txtNum_Docum.Text = ""

End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
  Buscar
End Sub

Private Sub optBanco_Click()
  Limpiar
  frBanco.Visible = True
  strOpcion = "C"
  txtBanco_Cod.SetFocus
End Sub

Private Sub optCancelados_Click()
  Limpiar
  frBanco.Visible = True
End Sub

Private Sub optDocEspe_Click()
  Limpiar
  frNroDoc.Visible = True
  strOpcion = "N"
  txtCod_TipDoc.SetFocus
End Sub

Private Sub optPendientes_Click()
  Limpiar
  frBanco.Visible = True
End Sub

Private Sub txtBanco_Cod_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion_Anexo_Banco("Num_Ruc", "", "", txtBanco_Cod, txtBanco_Des, 1, Me)
End Sub

Private Sub txtBanco_Des_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion_Anexo_Banco("Num_Ruc", "", "", txtBanco_Cod, txtBanco_Des, 1, Me)
End Sub

Private Sub txtCod_TipDoc_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion("Cod_TipDoc_Otros", "Des_TipDoc_Otros", "FI_TipDocum_Otros where ", txtCod_TipDoc, txtDes_TipDoc, 1, Me)
End Sub

Private Sub txtDes_TipDoc_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion("Cod_TipDoc_Otros", "Des_TipDoc_Otros", "FI_TipDocum_Otros where ", txtCod_TipDoc, txtDes_TipDoc, 2, Me)
End Sub

Private Sub txtFec_Ini_Change()
  GridEx1.ClearFields
  txtFec_Fin.Value = txtFec_Ini.Value
End Sub

Private Sub txtNum_Docum_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtNum_Docum_LostFocus()
  'txtNum_Docum = Format(txtNum_Docum, "00000000")
End Sub

Private Sub txtSer_Docum_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtSer_Docum_LostFocus()
  'txtSer_Docum = Format(txtSer_Docum, "000")
End Sub
