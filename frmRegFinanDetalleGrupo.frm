VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmRegFinanDetalleGrupo 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Agregar POs"
   ClientHeight    =   4665
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7830
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4665
   ScaleWidth      =   7830
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtImporte 
      Alignment       =   1  'Right Justify
      Height          =   315
      Left            =   1335
      TabIndex        =   5
      Text            =   "0"
      Top             =   3600
      Visible         =   0   'False
      Width           =   1185
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   510
      Left            =   2670
      TabIndex        =   6
      Top             =   4080
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   "0~0~AGREGAR~True~True~&Agregar~0~0~1~~0~False~False~&Agregar~~1~0~CANCELAR~True~True~&Cancelar~0~0~2~~0~False~False~&Cancelar~"
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin GridEX20.GridEX gexPOs 
      Height          =   2865
      Left            =   135
      TabIndex        =   4
      Top             =   645
      Width           =   7575
      _ExtentX        =   13361
      _ExtentY        =   5054
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      ContScroll      =   -1  'True
      AllowColumnDrag =   0   'False
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      ColumnsCount    =   2
      Column(1)       =   "frmRegFinanDetalleGrupo.frx":0000
      Column(2)       =   "frmRegFinanDetalleGrupo.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmRegFinanDetalleGrupo.frx":016C
      FormatStyle(2)  =   "frmRegFinanDetalleGrupo.frx":02A4
      FormatStyle(3)  =   "frmRegFinanDetalleGrupo.frx":0354
      FormatStyle(4)  =   "frmRegFinanDetalleGrupo.frx":0408
      FormatStyle(5)  =   "frmRegFinanDetalleGrupo.frx":04E0
      FormatStyle(6)  =   "frmRegFinanDetalleGrupo.frx":0598
      ImageCount      =   0
      PrinterProperties=   "frmRegFinanDetalleGrupo.frx":0678
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   495
      Left            =   6060
      TabIndex        =   3
      Top             =   90
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   873
      Custom          =   "0~0~BUSCAR~True~True~&Buscar~0~0~1~~0~False~False~&Buscar~"
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.TextBox txtCod_Grupo 
      Height          =   315
      Left            =   1515
      TabIndex        =   1
      Top             =   195
      Width           =   1185
   End
   Begin VB.Label Label2 
      Caption         =   "Importe"
      Height          =   225
      Left            =   270
      TabIndex        =   7
      Top             =   3645
      Width           =   1035
   End
   Begin VB.Label lblDes_Grupo 
      BorderStyle     =   1  'Fixed Single
      Height          =   315
      Left            =   2745
      TabIndex        =   2
      Top             =   195
      Width           =   3045
   End
   Begin VB.Label Label1 
      Caption         =   "Grupo"
      Height          =   225
      Left            =   450
      TabIndex        =   0
      Top             =   255
      Width           =   1035
   End
End
Attribute VB_Name = "frmRegFinanDetalleGrupo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Codigo As String, DESCRIPCION As String, sNum_Corre As String
Dim strSQL As String, sTit As String, sErr As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
On Error GoTo ErrMsPO
Dim iCol As Integer
    
    sTit = "Mostrar POs x Grupo"
    
    strSQL = "TG_SM_POs_por_Asignar_Financiamientos '" & txtCod_Grupo & "','" & vusu & "'"
    
    Set gexPOs.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    gexPOs.Columns("Cod_Cliente").Visible = False
    
    gexPOs.Columns("Sel").Width = 480
    gexPOs.Columns("Abr_Cliente").Width = 960
    gexPOs.Columns("Cod_Cliente").Width = 1500
    gexPOs.Columns("Cod_PurOrd").Width = 1440
    gexPOs.Columns("Fec_DespachoAct").Width = 1500
    gexPOs.Columns("Porcen_Cobertura_PO_Financiamiento").Width = 1500
    gexPOs.Columns("importe").Width = 1500
    gexPOs.Columns("flg_editable").Visible = False
    
    gexPOs.Columns("Sel").Caption = "Sel"
    gexPOs.Columns("Abr_Cliente").Caption = "Cliente"
    gexPOs.Columns("Cod_Cliente").Caption = "Cli"
    gexPOs.Columns("Cod_PurOrd").Caption = "P.O."
    gexPOs.Columns("Fec_DespachoAct").Caption = "F.Despacho"
    gexPOs.Columns("Porcen_Cobertura_PO_Financiamiento").Caption = "%Cobertura PO"
    gexPOs.Columns("Importe").Caption = "Importe a Financiar"
   
    gexPOs.Columns("Sel").ColumnType = jgexCheckBox
    

    
Exit Sub
ErrMsPO:
    sErr = err.Description
    MsgBox sErr, vbCritical + vbOKOnly, sTit
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
    Case "AGREGAR"
        GuardarRefPOs
    Case "CANCELAR"
        Unload Me
    End Select
End Sub

Private Sub GuardarRefPOs()
On Error GoTo ErrGrdPOs
Dim rstAux As ADODB.Recordset, cntAux As New ADODB.Connection
    
    sTit = "Guardar Referencia POs"
    
    Screen.MousePointer = 11
    
    gexPOs.Update
    Set rstAux = gexPOs.ADORecordset.Clone
    
    cntAux.Open cCONNECT
    cntAux.BeginTrans
    
    Do Until rstAux.EOF
        If CBool(rstAux!Sel) Then
            strSQL = "EXEC Fi_Up_Man_Docum_Cartas 'I', '" & sNum_Corre & _
            "', '', '', " & rstAux!Importe & ", '" & rstAux!Cod_PurOrd & "', 0, '" & rstAux!Cod_Cliente & "','','" & rstAux!Porcen_Cobertura_PO_Financiamiento & "'"
            cntAux.Execute strSQL, adExecuteNoRecords
        End If
        rstAux.MoveNext
    Loop
    cntAux.CommitTrans
    cntAux.Close: Set cntAux = Nothing
    Screen.MousePointer = 0
    Unload Me
Exit Sub
ErrGrdPOs:
    sErr = err.Description
    cntAux.RollbackTrans
    cntAux.Close: Set cntAux = Nothing
    Screen.MousePointer = 0
    MsgBox sErr, vbCritical + vbOKOnly, sTit
End Sub

Private Sub gexPOs_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
    If gexPOs.Columns("sel").Index = ColIndex Or gexPOs.Columns("importe").Index = ColIndex Or gexPOs.Columns("Porcen_Cobertura_PO_Financiamiento").Index = ColIndex Or gexPOs.Columns("FLG_EDITABLE").Index = ColIndex Then
    
            If gexPOs.Columns("Porcen_Cobertura_PO_Financiamiento").Index = ColIndex And gexPOs.Value(gexPOs.Columns("FLG_EDITABLE").Index) = "N" Then
                Cancel = True
            Else
                Cancel = False
            End If
            
    Else
            Cancel = True
    End If
    
End Sub

Private Sub txtCod_Grupo_Change()
    
    lblDes_Grupo = ""
    
    If Trim(Codigo) <> "" Then
        Exit Sub
    End If
    
    Load frmBuscaGrupo
    Set frmBuscaGrupo.oParent = Me
    frmBuscaGrupo.varTipo = "3"
    frmBuscaGrupo.txtCod_GrupoTex = Me.txtCod_Grupo.Text
    frmBuscaGrupo.CARGA_GRID
    frmBuscaGrupo.Show 1
    
    Set frmBuscaGrupo = Nothing
    
    If Trim(Codigo) <> "" Then
        Me.txtCod_Grupo.Text = Codigo
        Me.lblDes_Grupo = DESCRIPCION
        SendKeys "{TAB}"
    End If
    Codigo = ""
    DESCRIPCION = ""
End Sub

Private Sub txtImporte_GotFocus()
    SelectionText txtImporte
End Sub

Private Sub txtImporte_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        SendKeys "{TAB}"
    End If
End Sub
