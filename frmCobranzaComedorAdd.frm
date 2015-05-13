VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form frmCobranzaComedorAdd 
   Caption         =   "Form1"
   ClientHeight    =   8730
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   13095
   LinkTopic       =   "Form1"
   ScaleHeight     =   8730
   ScaleWidth      =   13095
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txt_ImpTotal_Cobra 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   4590
      TabIndex        =   37
      Text            =   "0.00"
      Top             =   7950
      Width           =   1215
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
      Left            =   1500
      Locked          =   -1  'True
      TabIndex        =   33
      Text            =   "0.00"
      Top             =   7920
      Width           =   1455
   End
   Begin VB.Frame Frame2 
      Appearance      =   0  'Flat
      Caption         =   " Datos del Movimiento Bancario "
      ForeColor       =   &H80000008&
      Height          =   1500
      Left            =   30
      TabIndex        =   20
      Top             =   60
      Width           =   13035
      Begin VB.TextBox txtDes_TipCobra 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2070
         TabIndex        =   27
         Top             =   330
         Width           =   3135
      End
      Begin VB.TextBox txtCod_TipCobra 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1260
         MaxLength       =   4
         TabIndex        =   0
         Top             =   330
         Width           =   765
      End
      Begin VB.TextBox txtCod_Moneda 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   1260
         MaxLength       =   4
         TabIndex        =   24
         Top             =   1050
         Width           =   795
      End
      Begin VB.TextBox txtDes_Moneda 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   2100
         TabIndex        =   26
         Top             =   1050
         Width           =   2385
      End
      Begin VB.TextBox txtTipo_Cambio 
         Alignment       =   1  'Right Justify
         Enabled         =   0   'False
         Height          =   285
         Left            =   11520
         TabIndex        =   25
         TabStop         =   0   'False
         Text            =   "0"
         Top             =   330
         Width           =   825
      End
      Begin VB.TextBox txtCuenta_Cod 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   7770
         MaxLength       =   3
         TabIndex        =   3
         Top             =   690
         Width           =   720
      End
      Begin VB.TextBox txtCuenta_Des 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   8505
         MaxLength       =   30
         TabIndex        =   4
         Top             =   690
         Width           =   3855
      End
      Begin VB.TextBox txtBanco_Cod 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1260
         MaxLength       =   3
         TabIndex        =   1
         Top             =   690
         Width           =   795
      End
      Begin VB.TextBox txtBanco_Des 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   2085
         MaxLength       =   30
         TabIndex        =   2
         Top             =   690
         Width           =   4845
      End
      Begin MSComCtl2.DTPicker dtpFechaMov 
         Height          =   315
         Left            =   6570
         TabIndex        =   32
         Top             =   270
         Width           =   1290
         _ExtentX        =   2275
         _ExtentY        =   556
         _Version        =   393216
         Format          =   86441985
         CurrentDate     =   37543
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Fecha :"
         Height          =   195
         Left            =   5910
         TabIndex        =   31
         Top             =   360
         Width           =   660
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Cobranza :"
         Height          =   195
         Left            =   90
         TabIndex        =   30
         Top             =   375
         Width           =   1125
      End
      Begin VB.Label Label11 
         Caption         =   "Moneda :"
         Height          =   255
         Left            =   120
         TabIndex        =   29
         Top             =   1065
         Width           =   735
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Cambio :"
         Height          =   195
         Left            =   10350
         TabIndex        =   28
         Top             =   360
         Width           =   975
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Cuenta :"
         Height          =   195
         Index           =   2
         Left            =   7050
         TabIndex        =   23
         Top             =   705
         Width           =   600
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Banco :"
         Height          =   195
         Index           =   1
         Left            =   90
         TabIndex        =   22
         Top             =   705
         Width           =   555
      End
   End
   Begin VB.Frame Frame3 
      Appearance      =   0  'Flat
      Caption         =   " Datos Planilla de Haberes "
      ForeColor       =   &H80000008&
      Height          =   1410
      Left            =   30
      TabIndex        =   21
      Top             =   1620
      Width           =   13035
      Begin VB.TextBox Txt_Tipo 
         BackColor       =   &H80000018&
         ForeColor       =   &H00FF0000&
         Height          =   315
         Left            =   150
         MaxLength       =   1
         TabIndex        =   5
         Top             =   990
         Width           =   495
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
         Left            =   10860
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   720
         Width           =   1455
      End
      Begin VB.OptionButton OptPrecotex 
         Caption         =   "Precotex"
         Height          =   255
         Left            =   2430
         TabIndex        =   39
         Top             =   360
         Value           =   -1  'True
         Width           =   1215
      End
      Begin VB.OptionButton OptZonia 
         Caption         =   "VyD"
         Height          =   255
         Left            =   3930
         TabIndex        =   38
         Top             =   360
         Width           =   1065
      End
      Begin VB.Frame FrmMes 
         BorderStyle     =   0  'None
         Height          =   615
         Left            =   3120
         TabIndex        =   14
         Top             =   780
         Width           =   3615
         Begin MSComCtl2.DTPicker DpAñoMes 
            Height          =   300
            Left            =   0
            TabIndex        =   42
            Top             =   210
            Width           =   1155
            _ExtentX        =   2037
            _ExtentY        =   529
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            CalendarBackColor=   -2147483624
            CalendarTitleBackColor=   -2147483628
            CustomFormat    =   "MMM yyyy"
            Format          =   86441987
            CurrentDate     =   38775
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Año-Mes"
            Height          =   195
            Left            =   30
            TabIndex        =   16
            Top             =   -30
            Width           =   630
         End
         Begin VB.Label lblPeriodoMes 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
            BorderStyle     =   1  'Fixed Single
            Enabled         =   0   'False
            ForeColor       =   &H80000008&
            Height          =   285
            Left            =   1200
            TabIndex        =   15
            Top             =   195
            Width           =   2355
         End
      End
      Begin VB.TextBox Txt_Planilla 
         BackColor       =   &H80000018&
         ForeColor       =   &H00FF0000&
         Height          =   315
         Left            =   660
         Locked          =   -1  'True
         TabIndex        =   41
         Top             =   990
         Width           =   2085
      End
      Begin VB.TextBox Txt_CorrePlanilla 
         BackColor       =   &H80000018&
         ForeColor       =   &H00FF0000&
         Height          =   315
         Left            =   6930
         TabIndex        =   6
         Top             =   975
         Width           =   2895
      End
      Begin VB.Frame FrmSemana 
         BorderStyle     =   0  'None
         Height          =   735
         Left            =   6915
         TabIndex        =   8
         Top             =   30
         Visible         =   0   'False
         Width           =   3615
         Begin VB.TextBox txtAñoSem 
            Alignment       =   2  'Center
            BackColor       =   &H80000018&
            Height          =   285
            Left            =   0
            MaxLength       =   4
            TabIndex        =   10
            Top             =   225
            Width           =   550
         End
         Begin VB.TextBox txtSemana 
            Alignment       =   2  'Center
            BackColor       =   &H80000018&
            Height          =   300
            Left            =   720
            MaxLength       =   2
            TabIndex        =   9
            Top             =   225
            Width           =   420
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "-"
            Height          =   195
            Left            =   605
            TabIndex        =   13
            Top             =   240
            Width           =   45
         End
         Begin VB.Label lblPeriodoSemana 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
            BorderStyle     =   1  'Fixed Single
            Enabled         =   0   'False
            ForeColor       =   &H80000008&
            Height          =   285
            Left            =   1200
            TabIndex        =   12
            Top             =   225
            Width           =   2355
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Año-Semana"
            Height          =   195
            Left            =   0
            TabIndex        =   11
            Top             =   0
            Width           =   915
         End
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Empresa que Aplica Dscto. :"
         Height          =   195
         Left            =   150
         TabIndex        =   40
         Top             =   360
         Width           =   2010
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Planilla"
         Height          =   195
         Index           =   0
         Left            =   6930
         TabIndex        =   17
         Top             =   750
         Width           =   495
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Planilla"
         Height          =   195
         Left            =   150
         TabIndex        =   18
         Top             =   780
         Width           =   855
      End
   End
   Begin GridEX20.GridEX gexGrid1 
      Height          =   4785
      Left            =   30
      TabIndex        =   19
      Top             =   3060
      Width           =   13035
      _ExtentX        =   22992
      _ExtentY        =   8440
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
      ColumnsCount    =   3
      Column(1)       =   "frmCobranzaComedorAdd.frx":0000
      Column(2)       =   "frmCobranzaComedorAdd.frx":00F4
      Column(3)       =   "frmCobranzaComedorAdd.frx":01E0
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmCobranzaComedorAdd.frx":02AC
      FormatStyle(2)  =   "frmCobranzaComedorAdd.frx":03E4
      FormatStyle(3)  =   "frmCobranzaComedorAdd.frx":0494
      FormatStyle(4)  =   "frmCobranzaComedorAdd.frx":0548
      FormatStyle(5)  =   "frmCobranzaComedorAdd.frx":0620
      FormatStyle(6)  =   "frmCobranzaComedorAdd.frx":06D8
      ImageCount      =   0
      PrinterProperties=   "frmCobranzaComedorAdd.frx":07B8
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   630
      Left            =   8700
      TabIndex        =   35
      Top             =   7890
      Width           =   2820
      _ExtentX        =   4974
      _ExtentY        =   1111
      Custom          =   $"frmCobranzaComedorAdd.frx":0990
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1350
      ControlHeigth   =   600
      ControlSeparator=   70
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Total Banco :"
      Height          =   195
      Left            =   3240
      TabIndex        =   36
      Top             =   7950
      Width           =   960
   End
   Begin VB.Label Label17 
      Caption         =   "Total Planilla :"
      Height          =   285
      Left            =   150
      TabIndex        =   34
      Top             =   7935
      Width           =   1305
   End
End
Attribute VB_Name = "frmCobranzaComedorAdd"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo As String, DESCRIPCION As String
Dim strSQL As String
Dim intTransaccion As Long, StrOption As String, strCod_Anxo As String, lfSalvar As Boolean

Private Sub Form_Load()
    FrmMes.Top = 780
    FrmMes.Left = 3120
    FrmMes.Width = 3615
    FrmMes.Height = 615
    
    FrmSemana.Top = FrmMes.Top
    FrmSemana.Left = FrmMes.Left
    FrmSemana.Width = FrmMes.Width
    FrmSemana.Height = FrmMes.Height
      
    DpAñoMes.Value = Date
    dtpFechaMov.Value = Date
    txtTipo_Cambio = DevuelveCampo("Select dbo.SM_OBTIENE_TIPO_CAMBIO_COMPRA('" & dtpFechaMov.Value & "')", cCONNECT)
    
    intTransaccion = 0
    
    Call Tipo_Cobranza
End Sub

Sub Tipo_Cobranza()
    txtCod_TipCobra = DevuelveCampo("select Cod_TipCobranza from Cn_Ventas_Tipos_Cobranza Where Cod_TipCobranza = '010'", cCONNECT)
    If txtCod_TipCobra <> "" Then
       txtDes_TipCobra = DevuelveCampo("select Descripcion from Cn_Ventas_Tipos_Cobranza Where Cod_TipCobranza = '010'", cCONNECT)
    Else
       txtDes_TipCobra = ""
    End If
End Sub

Private Sub dtpFechaMov_Change()
    txtTipo_Cambio = DevuelveCampo("Select dbo.SM_OBTIENE_TIPO_CAMBIO_COMPRA('" & dtpFechaMov.Value & "')", cCONNECT)
End Sub

Private Sub CmdCargar_Click()
    Call CARGA_FACTURAS_PENDIENTES_RRHH
End Sub

Private Function lfSalvar_Datos() As Boolean
    On Error GoTo hand
    
    Dim SQL As String
    
    If lfGenera_Temporal Then
        SQL = "CN_VENTAS_GENERAR_NUEVA_TRANSACCION_COBRANZAS " & intTransaccion
        Call ExecuteCommandSQL(cCONNECT, SQL)
        lfSalvar_Datos = True
    Else
        lfSalvar_Datos = False
    End If
    
    Exit Function
hand:
    errores err.Number
    lfSalvar_Datos = False
End Function

Private Function lfGenera_Temporal() As Boolean

    On Error GoTo hand
    
    Dim rs As ADODB.Recordset
    Dim SQL As String
    Dim I As Integer
    Dim strCod_Cobranza As String, strFlg_Debe_Haber As String
    
    gexGrid1.Redraw = False
    
    SQL = "TM_VENTAS_TRANSACCIONES_COBRANZAS_INSERT 'I'," & intTransaccion & ",'" & dtpFechaMov.Value & "'," & 0 & ",'" _
          & txtCod_TipCobra & "','C','0144','" & txtBanco_Cod.Text & "','" & txtCuenta_Cod.Text & "','','','','" & txtCod_Moneda & "','','" _
          & vusu & "','" & ComputerName & "','N','N'"
            
    Set rs = CargarRecordSetDesconectado(SQL, cCONNECT)
    
    If Not (rs.BOF Or rs.EOF) Then
        intTransaccion = rs!Num_Transaccion
        strCod_Cobranza = rs!Cod_Concepto_Cobranza
        strFlg_Debe_Haber = rs!Flg_Debe_Haber
    End If
    
    StrOption = "I"
    
    If txt_ImpTotal_Cobra.Text <> 0 Then
        SQL = "TM_Ventas_Transacciones_Cobranzas_DETALLE_MAN '" & StrOption & "'," & intTransaccion & ",'" & dtpFechaMov.Value & "'," _
              & 0 & "," & 0 & ",'" & strCod_Cobranza & "','" & strFlg_Debe_Haber & "',''," & txt_ImpTotal_Cobra.Text & ",''," & txtTipo_Cambio & ",'S'," & 0
        Call ExecuteCommandSQL(cCONNECT, SQL)
    End If
    
    gexGrid1.MoveFirst
    For I = 1 To gexGrid1.RowCount
      SQL = "TM_Ventas_Transacciones_Cobranzas_DETALLE_MAN '" & StrOption & "'," & intTransaccion & ",'" & dtpFechaMov.Value & "',0,0,'" _
            & gexGrid1.Value(gexGrid1.Columns("Cod_Cobranza").Index) & "','" & gexGrid1.Value(gexGrid1.Columns("Debe_Haber").Index) & "','" _
            & gexGrid1.Value(gexGrid1.Columns("Correlativo").Index) & "','" & gexGrid1.Value(gexGrid1.Columns("Monto_Aceptado").Index) & "','" _
            & gexGrid1.Value(gexGrid1.Columns("Observacion").Index) & "'," & gexGrid1.Value(gexGrid1.Columns("Tipo_Cambio").Index) & ",'S'," _
            & gexGrid1.Value(gexGrid1.Columns("Otro_Tip_Cambio").Index)
            
      Call ExecuteCommandSQL(cCONNECT, SQL)
      gexGrid1.MoveNext
    Next
    
    'GridEX1.MoveFirst
    'For I = 1 To GridEX1.RowCount
    '  If GridEX1.Value(GridEX1.Columns("Sel").Index) Then
    '    SQL = "TM_Ventas_Transacciones_Cobranzas_DETALLE_MAN '" & StrOption & "'," & intTransaccion & ",'" & txtFecha.Text & "',0,0,'" _
    '          & GridEX1.Value(GridEX1.Columns("Cod").Index) & "','" & GridEX1.Value(GridEX1.Columns("flg").Index) & "','" & "" & "','" _
    '          & IIf(GridEX1.Value(GridEX1.Columns("flg").Index) = "D", GridEX1.Value(GridEX1.Columns("Imp_Debe").Index), GridEX1.Value(GridEX1.Columns("Imp_Haber").Index)) & "','" _
    '          & GridEX1.Value(GridEX1.Columns("Observacion").Index) & "'," & txtTipo_Cambio & ",'S'," & txtOtro_Tipo_Cambio
    '    Call ExecuteCommandSQL(cCONNECT, SQL)
    '  End If
    '  GridEX1.MoveNext
    'Next
    
    StrOption = "U"
    gexGrid1.Redraw = True
    lfGenera_Temporal = True
    
    'With frmTransaccionesAddCuadre
    '  .strSQL = "TM_VENTAS_MUESTRA_CUADRE_COBRANZAS " & intTransaccion
    '  .intNum_Transaccion = intTransaccion
    '  .strCod_Anexo = strCod_Anxo
    '  .strCod_TipAnexo = txtCod_TipAne
    '  .strCod_Moneda = txtCod_Moneda
    '  .dFecha = dtpFechaMov.Value
    '  .CARGA_GRID
    '  .Caption = "Detalle de Transaccion del Cliente " & txtDes_TipAne
    '  .Show 1
    '  lfGenera_Cuadre = .lfAceptar
    'End With
    
    Exit Function
    Resume
hand:
    
    gexGrid1.Redraw = True
    errores err.Number
    Set rs = Nothing
    lfGenera_Temporal = False
End Function


Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
    Case "GENERAR"
        If CDbl(txt_ImpTotal_Cobra) = 0 Then
            MsgBox "Ingrese Importe a Cobrar", vbInformation, Me.Caption
            txt_ImpTotal_Cobra.SetFocus
            Exit Sub
        End If
        
        If MsgBox("Esta seguro de Generar una nueva Transacción ", vbYesNo + vbQuestion, "IMPORTANTE") = vbYes Then
            If lfSalvar_Datos Then
                lfSalvar = True
                Unload Me
            End If
        End If
    
    Case "SALIR"
         Unload Me

    End Select
End Sub

Private Sub Txt_Planilla_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.Txt_Planilla.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR(3)
        Else
            Call Me.BUSCA_TIPTRABAJADOR(1)
        End If
    End If
End Sub

Private Sub Txt_Tipo_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        If Trim(Me.Txt_Tipo.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR(3)
        Else
            Call Me.BUSCA_TIPTRABAJADOR(1)
        End If
        Txt_CorrePlanilla.Tag = ""
        Txt_CorrePlanilla.Text = ""
        
        DpAñoMes.Value = Date
        lblPeriodoMes.Caption = ""
        
        txtSemana.Text = ""
        txtAñoSem.Text = ""
        lblPeriodoSemana.Caption = ""
        
        Select Case UCase(Trim(Txt_Tipo))
            Case "E"
                FrmSemana.Visible = False
                FrmMes.Visible = True

                Call OBTIENE_PERIODO_MES
                DpAñoMes.SetFocus
            Case "P"
                FrmSemana.Visible = False
                FrmMes.Visible = True
                
                DpAñoMes.SetFocus
            Case "O"
                FrmSemana.Visible = True
                FrmMes.Visible = False
                txtAñoSem.SetFocus
        End Select
  Else
        Txt_Tipo = UCase(Txt_Tipo.Text)
  End If
End Sub

Private Sub Txt_CorrePlanilla_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode <> 13 Then KeyCode = 0
End Sub

Private Sub Txt_CorrePlanilla_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    Call Me.BUSCAPLANILLA
    CmdCargar.SetFocus
  Else
    KeyAscii = 0
  End If
End Sub

Private Sub txtAñoSem_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        txtSemana.SetFocus
    End If
End Sub

Private Sub txtBanco_Cod_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       Call Busca_Opcion("Cod_Banco", "Nom_Banco", " TG_Banco Where len(rtrim(Nom_Banco))>0 and Flg_Operativo = '*' and ", txtBanco_Cod, txtBanco_Des, 1, Me)
'       SendKeys "{TAB}"
'       txtCuenta_Cod.SetFocus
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
    Call Moneda_Cuenta
  End If
End Sub

Private Sub txtCuenta_Cod_LostFocus()
  txtCuenta_Cod = Format(txtCuenta_Cod, "000")
End Sub

Private Sub txtCuenta_Des_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion_Cuenta("Sec_Cuenta_Banco", "cod_cuenta", "Tg_Bancos_Cuentas where Cod_Banco ='" & txtBanco_Cod & "' and ", txtCuenta_Cod, txtCuenta_Des, 2, Me)
End Sub

Private Sub txtCod_TipCobra_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    Call Busca_Opcion_Store("Cn_Ventas_Muestra_Tipos_Cobranza_Permitidos '" & vusu & "'", txtCod_TipCobra, txtDes_TipCobra, 1, Me)
    txtBanco_Cod.SetFocus
  End If
End Sub

Private Sub txtCod_TipDocCobra_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion("Cod_TipDoc", "Des_TipDoc", " CN_TiposDocum where Flg_Doc_Cobranza = '*' and ", txtCod_TipCobra, txtDes_TipCobra, 1, Me)
End Sub

Private Sub TxtSemana_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtSemana.Text) = "" Then
            Call Me.BUSCA_SEMANA(3)
        Else
            Call Me.BUSCA_SEMANA(1)
        End If
        KeyAscii = 0
        Txt_CorrePlanilla.SetFocus
    Else
        Call SoloNumeros(Me.txtSemana, KeyAscii, False, 0, 2)
    End If
End Sub

Private Sub txt_ImpTotal_Doc_Cobra_Change()
    If txt_ImpTotal_Doc_Cobra = "" Then txt_ImpTotal_Doc_Cobra = 0
End Sub

Private Sub txt_ImpTotal_Doc_Cobra_GotFocus()
    SendKeys "{Home}+{End}"
End Sub

Private Sub txt_ImpTotal_Doc_Cobra_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{TAB}"
    SoloNumeros txt_ImpTotal_Doc_Cobra, KeyAscii, True, 2, 9
End Sub

Private Sub OptPrecotex_Click()
    Call Buscar_RRHH_Limpiar
End Sub

Private Sub OptZonia_Click()
    Call Buscar_RRHH_Limpiar
End Sub

Sub Moneda_Cuenta()
 txtCod_Moneda = DevuelveCampo("select Cod_Moneda from tg_bancos_cuentas Where Cod_Banco = '" & txtBanco_Cod & "' and Sec_Cuenta_Banco = '" & txtCuenta_Cod & "'", cCONNECT)
 If txtCod_Moneda <> "" Then
    txtDes_Moneda = DevuelveCampo("select Nom_Moneda from tg_moneda Where Cod_Moneda = '" & txtCod_Moneda & "'", cCONNECT)
    txtCod_Moneda.Enabled = False
    txtDes_Moneda.Enabled = False
 Else
    txtDes_Moneda = ""
    txtCod_Moneda.Enabled = True
    txtDes_Moneda.Enabled = True
 End If
End Sub

Public Sub BUSCA_TIPTRABAJADOR(Tipo As Integer)
    On Error GoTo hand
    Select Case Tipo
        Case 1:
            strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Me.Txt_Tipo.Text) & "' and cod_fabrica='001'"
            Me.Txt_Planilla.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
        Case 2, 3:
            Dim oTipo As New frmBusqGeneral
            Dim rs As New ADODB.Recordset
            Set oTipo.oParent = Me
            
            If Tipo = 2 Then
                oTipo.SQuery = "SELECT Tip_Planilla as 'Código', Descripción as 'Descripción' FROM Rh_Tipo_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Planilla.Text) & "%' and cod_fabrica='001' ORDER BY Descripción"
            Else
                oTipo.SQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla where  cod_fabrica='001' ORDER BY Descripción"
            End If
                    
            oTipo.CARGAR_DATOS
            oTipo.Show 1
            If Codigo <> "" Then
                Me.Txt_Tipo = Trim(Codigo)
                Me.Txt_Planilla = Trim(DESCRIPCION)
            End If
            Set oTipo = Nothing
            Set rs = Nothing
    End Select
    Codigo = ""
    DESCRIPCION = ""
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO PLANILLA"
End Sub
Private Sub OBTIENE_PERIODO_MES()
    Dim sMesActual As String
    Dim sAno As String

    sAno = CStr(Year(DpAñoMes.Value))
    sMesActual = Right("00" & CStr(Month(DpAñoMes.Value)), 2)
    
    If OptPrecotex.Value = True Then
        strSQL = "SELECT PERIODO = ASISTENCIA.DBO.RH_DEVUELVE_PERIODO_PLANILLA_EMPLEADOS_HORAS_MES('" & sAno & "','" & sMesActual & "')"
    Else
        strSQL = "SELECT PERIODO = VYD.DBO.RH_DEVUELVE_PERIODO_PLANILLA_EMPLEADOS_HORAS_MES('" & sAno & "','" & sMesActual & "')"
    End If
    lblPeriodoMes.Caption = DevuelveCampo(strSQL, cCONNECT)
End Sub
Public Sub BUSCA_SEMANA(Tipo As Integer)

    Txt_CorrePlanilla.Tag = ""
    Txt_CorrePlanilla.Text = ""
        
    Select Case Tipo
        Case 1:
            strSQL = "SELECT CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM ASISTENCIA.DBO.TG_ANOSEM WHERE Ano = '" & Me.txtAñoSem.Text & "' AND SEMANA = '" & Me.txtSemana.Text & "' order by Fec_Inicio"
            lblPeriodoSemana.Caption = Trim(DevuelveCampo(strSQL, cCONNECT))
        Case 2, 3:
            Dim oTipo As New frmBusqGeneral
            Dim rs As New ADODB.Recordset
            Set oTipo.oParent = Me
            
            If Tipo = 2 Then
                'oTipo.sQuery = "SELECT Semana, CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '2002'"
            Else
                oTipo.SQuery = "SELECT Semana, CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM ASISTENCIA.DBO.TG_ANOSEM WHERE Ano = '" & Me.txtAñoSem.Text & "' order by Fec_Inicio"
            End If
            
            oTipo.CARGAR_DATOS
            oTipo.Show 1
            If Codigo <> "" Then
                Me.txtSemana.Text = Trim(Codigo)
                Me.lblPeriodoSemana.Caption = Trim(DESCRIPCION)
                Codigo = "": DESCRIPCION = ""
            End If
            Set oTipo = Nothing
            Set rs = Nothing
    End Select
End Sub
Public Sub BUSCAPLANILLA()
    On Error GoTo hand
    
    Dim oTipo As New frmBusqGeneral
    Dim rs As New ADODB.Recordset
    Dim sAno As String
    Dim sMes As String
    
    If UCase(Txt_Tipo.Text) = "O" Then
        sMes = txtSemana
        sAno = txtAñoSem
    Else
        sMes = Format(DpAñoMes, "mm")
        sAno = Format(DpAñoMes, "yyyy")
    End If

    Set oTipo.oParent = Me
    
    If OptPrecotex.Value = True Then
        oTipo.SQuery = "EXEC ASISTENCIA.DBO.SM_MUESTRA_PLANILLAS_ANO_MES '001', '" & Txt_Tipo & "','" & sAno & "','" & sMes & "'"
    Else
        oTipo.SQuery = "EXEC VYD.DBO.SM_MUESTRA_PLANILLAS_ANO_MES '001', '" & Txt_Tipo & "','" & sAno & "','" & sMes & "'"
    End If
    
    oTipo.CARGAR_DATOS
    With oTipo.DGridLista
        With .Columns("NUM_CORRE_PLANILLA")
            .Caption = "PLANILLA"
            .TextAlignment = jgexAlignCenter
            .Width = 1000
        End With
        With .Columns("CLASE")
            .Caption = "CLASE DE PLANILLA"
            .TextAlignment = jgexAlignLeft
            .Width = 3500
        End With
        With .Columns("ESTADO")
            .Caption = "ESTADO"
            .TextAlignment = jgexAlignCenter
            .Width = 3000
        End With
    End With
    
    oTipo.Show 1
    If Codigo <> "" Then
       Txt_CorrePlanilla.Tag = Trim(Codigo)
       Txt_CorrePlanilla.Text = Trim(DESCRIPCION)
    End If
    Set oTipo = Nothing
    Set rs = Nothing
    Codigo = ""
    DESCRIPCION = ""
    Exit Sub
    
hand:
    MsgBox err.Description, vbCritical, "BUSCAPLANILLA"
End Sub

Private Sub Buscar_RRHH_Limpiar()
    Txt_Tipo.Text = ""
    Txt_Planilla.Text = ""
    txtAñoSem.Text = ""
    txtSemana.Text = ""
    lblPeriodoMes.Caption = ""
    lblPeriodoSemana.Caption = ""
    Txt_CorrePlanilla.Tag = ""
    Txt_CorrePlanilla.Text = ""
    
    Txt_Tipo.SetFocus
End Sub

Public Sub CARGA_FACTURAS_PENDIENTES_RRHH()
On Error GoTo hand
Dim SQL As String
Dim vEmpresa As String
Dim Cod_TipAnexo As String, strCod_Anxo As String

Set RsGrid1 = New ADODB.Recordset
RsGrid1.CursorLocation = adUseClient

If OptPrecotex.Value = True Then
    vEmpresa = "ASISTENCIA"
Else
    vEmpresa = "VYD"
End If

Cod_TipAnexo = "C"
strCod_Anxo = "0144"

SQL = "Ventas_Muestra_Docum_Pedientes_Cobranzas_RRHH_Comedor '" & Cod_TipAnexo & "','" & strCod_Anxo & "','" & txtCod_Moneda & "','" & dtpFechaMov.Value & "',0,'" & vEmpresa & "','" & Txt_Tipo.Text & "'," & Txt_CorrePlanilla.Tag & ""

Set RsGrid1 = CargarRecordSetDesconectado(SQL, cCONNECT)

Set gexGrid1.ADORecordset = RsGrid1
ConfigurarGrid gexGrid1

If RsGrid1.RecordCount Then
    TxtMonto1 = CALCULA_MONTO_TOTAL(RsGrid1)
End If

txt_ImpTotal_Cobra.SetFocus

Exit Sub
Resume
hand:
ErrorHandler err, "CARGA_FACTURAS_PENDIENTES"
End Sub

Sub ConfigurarGrid(mGridEx As GridEx)
    mGridEx.Columns("Numero").Width = 1505
    mGridEx.Columns("Fecha").Width = 1045
    mGridEx.Columns("Moneda").Width = 720
    gexGrid1.Columns("Tipo_Cambio").Width = 1065
    gexGrid1.Columns("Monto_Origen").Width = 1500
    gexGrid1.Columns("Monto_Origen1").Width = 1365
    mGridEx.Columns("Correlativo").Visible = False
    mGridEx.Columns("Monto_Origen1").Visible = False
    mGridEx.Columns("Cod_Cobranza").Visible = False
    mGridEx.Columns("Debe_Haber").Visible = False
    mGridEx.Columns("Tran_TipMonDoc").Visible = False
    mGridEx.Columns("Doc_TipMonDoc").Visible = False
    mGridEx.Columns("Monto_Origen").Format = "###,###.00"
    mGridEx.Columns("Monto_Aceptado").Format = "###,###.00"
    mGridEx.Columns("Otro_tip_Cambio").Format = "###,###.######"
End Sub

Private Function CALCULA_MONTO_TOTAL(ByVal mRS As ADODB.Recordset) As String
    Dim Monto As Double
    Dim I As Integer
    Monto = 0
    mRS.MoveFirst
    For I = 1 To mRS.RecordCount
        Monto = Monto + mRS.Fields("Monto_Aceptado").Value
        mRS.MoveNext
    Next
    CALCULA_MONTO_TOTAL = Format(Monto, "###,###.00")
End Function
