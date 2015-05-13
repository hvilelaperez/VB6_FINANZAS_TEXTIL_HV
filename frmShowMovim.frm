VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmShowMovim 
   Caption         =   "Movimientos "
   ClientHeight    =   8145
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12525
   LinkTopic       =   "Form1"
   ScaleHeight     =   8145
   ScaleWidth      =   12525
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraAsiento 
      Caption         =   "Seleccione Asiento"
      Height          =   2130
      Left            =   4305
      TabIndex        =   2
      Top             =   5040
      Visible         =   0   'False
      Width           =   3915
      Begin VB.ListBox lstAsientos 
         Height          =   1035
         ItemData        =   "frmShowMovim.frx":0000
         Left            =   150
         List            =   "frmShowMovim.frx":0002
         TabIndex        =   3
         Top             =   285
         Width           =   3600
      End
      Begin FunctionsButtons.FunctButt FunctButt3 
         Height          =   510
         Left            =   720
         TabIndex        =   4
         Top             =   1425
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
   Begin GridEX20.GridEX GridEX1 
      Height          =   6870
      Left            =   75
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   105
      Width           =   12375
      _ExtentX        =   21828
      _ExtentY        =   12118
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
      Column(1)       =   "frmShowMovim.frx":0004
      Column(2)       =   "frmShowMovim.frx":00CC
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmShowMovim.frx":0170
      FormatStyle(2)  =   "frmShowMovim.frx":02A8
      FormatStyle(3)  =   "frmShowMovim.frx":0358
      FormatStyle(4)  =   "frmShowMovim.frx":040C
      FormatStyle(5)  =   "frmShowMovim.frx":04E4
      FormatStyle(6)  =   "frmShowMovim.frx":059C
      FormatStyle(7)  =   "frmShowMovim.frx":067C
      FormatStyle(8)  =   "frmShowMovim.frx":0728
      ImageCount      =   0
      PrinterProperties=   "frmShowMovim.frx":07D8
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   675
      Left            =   4702
      TabIndex        =   1
      Top             =   7200
      Width           =   3120
      _ExtentX        =   5503
      _ExtentY        =   1191
      Custom          =   $"frmShowMovim.frx":09B0
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1000
      ControlHeigth   =   650
      ControlSeparator=   40
   End
End
Attribute VB_Name = "frmShowMovim"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public sCod_Banco As String
Public sSec_Banco_cuenta As String
Public sFec_Inicio As String
Public sFec_Final As String
Public xNum_Transaccion As Long
Public sTansac_Cod As String
Public sCod_TipoDiario As String
Public sAnioReg As String
Public sMesReg As String
Public sNumReg As String
Public sTipo As String
Public sOpcion  As String

Dim sAno As String
Dim sMes As String
Dim lNum_Registro As Long

Public Sub Buscar()

On Error GoTo dprDepurar

Dim sSql As String
Dim iNum_Transaccion As Long
Dim sTipo_Fecha As String

If sTipo = "CONTABLE" Then
    sTipo_Fecha = "M"
Else
    sTipo_Fecha = "C"
End If

If GridEX1.RowCount > 0 Then
    iNum_Transaccion = GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index)
End If

sSql = "Fi_Muestra_Mov_Bancarios_Resumido '" & sCod_Banco & "','" & sSec_Banco_cuenta & "','" & sFec_Inicio & "','" & sFec_Final & "','" & "" & "','" & "" & "','" & "" & "','" & sOpcion & "','" & sTipo_Fecha & "'," & xNum_Transaccion & ",'" & sTansac_Cod & "','" & sCod_TipoDiario & "','" & sAnioReg & "','" & sMesReg & "','" & sNumReg & "'"

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sSql, cCONNECT)

GridEX1.Columns("Sec_Operacion").Width = 300
GridEX1.Columns("Sec_Operacion").Caption = "Sec"
GridEX1.Columns("Fec_Operacion").Width = 1230
GridEX1.Columns("Transaccion").Width = 2250
GridEX1.Columns("Importe").Width = 1080
GridEX1.Columns("Importe").Format = "###,###.00"
GridEX1.Columns("Banco_Destino").Width = 1500
GridEX1.Columns("Cuenta_Destino").Width = 2065
GridEX1.Columns("Anexo").Width = 2340
GridEX1.Columns("Nro_Cheque").Width = 1710
GridEX1.Columns("Nro_Carta").Width = 1185
GridEX1.Columns("Conciliado").Width = 870
GridEX1.Columns("Comprobante").Width = 850
GridEX1.Columns("Tip_DocCancel").Width = 1245
GridEX1.Columns("Stat_DocCancel").Width = 1305

GridEX1.Columns("Num_Transaccion").Visible = True
GridEX1.Columns("Cod_Transaccion").Visible = False
GridEX1.Columns("Cod_Banco").Visible = False

GridEX1.Columns("SEL.").ColumnType = jgexCheckBox
GridEX1.Columns("SEL.").Visible = True
GridEX1.Columns("SEL.").EditType = jgexEditCheckBox
GridEX1.Columns("SEL.").Width = 500


If sOpcion <> 1 Then
    GridEX1.Columns("Nom_Banco_Origen").Visible = True
    GridEX1.Columns("Cuenta_Origen").Visible = True
    
    GridEX1.Columns("Nom_Banco_Origen").Width = 1500
    GridEX1.Columns("Cuenta_Origen").Width = 1606
    
Else
    GridEX1.Columns("Nom_Banco_Origen").Visible = False
    GridEX1.Columns("Cuenta_Origen").Visible = False

End If
GridEX1.ContinuousScroll = True


Call GridEX1.Find(GridEX1.Columns("Num_Transaccion").Index, jgexEqual, iNum_Transaccion)

Exit Sub

dprDepurar:

errores err.Number
  
End Sub


Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "VERDETALLE"
        If GridEX1.RowCount = 0 Then Exit Sub
          
          With frmRegMovDetalle
             If DevuelveCampo("select Flg_Planilla_Letra From FI_Tipo_Transaccion Where Cod_Transaccion = " & GridEX1.Value(GridEX1.Columns("Cod_Transaccion").Index), cCONNECT) = "N" Then .FunctButt1.ChangeProperty "VISIBLE", 3, "FALSE"
             
             If DevuelveCampo("select Flg_Modificable from Fi_Tipo_Transaccion Where Cod_Transaccion = '" & GridEX1.Value(GridEX1.Columns("Cod_Transaccion").Index) & "'", cCONNECT) = "N" Then
                .FunctButt1.ChangeProperty "VISIBLE", 0, "FALSE"
                .FunctButt1.ChangeProperty "VISIBLE", 1, "FALSE"
                .FunctButt1.ChangeProperty "VISIBLE", 2, "FALSE"
                .FunctButt1.ChangeProperty "VISIBLE", 3, "FALSE"
              End If
             
            .Caption = "CONSULTA"
            .strSQL = "Fi_Muestra_Detalle_Mov_Bancarios " & GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index)
            .intNum_Transaccion = GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index)
            .strCod_Transaccion = GridEX1.Value(GridEX1.Columns("Cod_Transaccion").Index)
            .sFlg_ChequeDiversos = GridEX1.Value(GridEX1.Columns("Flg_ChequeDiversos").Index)
            
            .Buscar
            .FunctButt1.Visible = False
            .Show 1
            
            Buscar
            Call GridEX1.Find(GridEX1.Columns("Num_Transaccion").Index, jgexEqual, .intNum_Transaccion)
            
          End With
          Set frmRegMovDetalle = Nothing
          
        Case "VERVOUCHER"
            If GridEX1.RowCount = 0 Then Exit Sub
            MuestraVoucher
        Case "SALIR"
            Unload Me
        
    End Select
End Sub

Private Sub MuestraVoucher()
On Error GoTo errx
Dim sSql As String
Dim rsAsientos As ADODB.Recordset

sSql = "FI_Muestra_Data_Asientos $"
sSql = VBsprintf(sSql, GridEX1.Value(GridEX1.Columns("num_Transaccion").Index))

lstAsientos.Clear
Set rsAsientos = GetDataSet(cCONNECT, sSql)
If Not rsAsientos Is Nothing Then
    If RTrim(rsAsientos!Cod_TipoDiario) <> "" Then
        lstAsientos.AddItem "Voucher Original" & Space(200) & "1"
    End If
    
    If RTrim(rsAsientos!Cod_tipoDiario_Diferido) <> "" Then
        lstAsientos.AddItem "Voucher Diferido" & Space(200) & "2"
    End If
    
    If RTrim(rsAsientos!Cod_tipoDiario_Extorno) <> "" Then
        lstAsientos.AddItem "Voucher Extorno" & Space(200) & "3"
    End If
    rsAsientos.Close
End If
Set rsAsientos = Nothing

If lstAsientos.ListCount = 1 Then
    lstAsientos.ListIndex = 0
    MuestraVoucher2
Else
    Me.fraAsiento.Visible = True
End If

Exit Sub
errx:
    errores err.Number
End Sub

Private Sub MuestraVoucher2()
On Error GoTo errx
Dim sSql As String
Dim rsAsientos As ADODB.Recordset


sSql = "FI_Muestra_Data_Asientos $"
sSql = VBsprintf(sSql, GridEX1.Value(GridEX1.Columns("num_Transaccion").Index))

Set rsAsientos = GetDataSet(cCONNECT, sSql)

If lstAsientos.ListIndex <> -1 Then
    If Right(lstAsientos.List(lstAsientos.ListIndex), 1) = "1" Then
        sCod_TipoDiario = rsAsientos!Cod_TipoDiario
        sAno = rsAsientos!Ano_Contable
        sMes = rsAsientos!Mes_Contable
        lNum_Registro = rsAsientos!Num_Registro
                
    End If
    
    If Right(lstAsientos.List(lstAsientos.ListIndex - 1), 1) = "2" Then
        sCod_TipoDiario = rsAsientos!Cod_tipoDiario_Diferido
        sAno = rsAsientos!Ano_contable_Diferido
        sMes = rsAsientos!Mes_Contable_Diferido
        lNum_Registro = rsAsientos!num_Registro_Diferido
        
        
    End If
    
    If Right(lstAsientos.List(lstAsientos.ListIndex - 1), 1) = "3" Then
        sCod_TipoDiario = rsAsientos!Cod_tipoDiario_Extorno
        sAno = rsAsientos!Ano_contable_Extorno
        sMes = rsAsientos!Mes_Contable_Extorno
        lNum_Registro = rsAsientos!num_Registro_Extorno
                
    End If
    rsAsientos.Close
Else
    sCod_TipoDiario = ""
    sAno = ""
    sMes = ""
    lNum_Registro = 0
End If
Set rsAsientos = Nothing

    Load frmShowVoucher
    frmShowVoucher.sCod_TipoDiario = sCod_TipoDiario
    frmShowVoucher.sAno = sAno
    frmShowVoucher.sMes = sMes
    frmShowVoucher.lNum_Registro = lNum_Registro
    frmShowVoucher.lNum_Transaccion = GridEX1.Value(GridEX1.Columns("num_Transaccion").Index)
    frmShowVoucher.dImporte = GridEX1.Value(GridEX1.Columns("Importe").Index)
    frmShowVoucher.FunctButt1.ChangeProperty "ENABLED", 1, False
    frmShowVoucher.FunctButt1.ChangeProperty "ENABLED", 2, False
    
    frmShowVoucher.Buscar
    frmShowVoucher.Show vbModal
    Set frmShowVoucher = Nothing
    
    Me.fraAsiento.Visible = False


Exit Sub
errx:
    errores err.Number

End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            MuestraVoucher2
        Case "CANCELAR"
            Me.fraAsiento.Visible = False
    End Select
End Sub

