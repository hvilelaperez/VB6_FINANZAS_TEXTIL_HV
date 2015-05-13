VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmProcesoConciliacionBancaria 
   Caption         =   "Proceso Conciliación Bancaria"
   ClientHeight    =   1455
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4245
   LinkTopic       =   "Form1"
   ScaleHeight     =   1455
   ScaleWidth      =   4245
   StartUpPosition =   2  'CenterScreen
   Begin MSComCtl2.DTPicker dtpFecha 
      Height          =   315
      Left            =   2100
      TabIndex        =   0
      Top             =   165
      Width           =   1155
      _ExtentX        =   2037
      _ExtentY        =   556
      _Version        =   393216
      CustomFormat    =   "MM / yyyy"
      Format          =   23986179
      CurrentDate     =   37543
   End
   Begin FunctionsButtons.FunctButt FunctButt3 
      Height          =   510
      Left            =   885
      TabIndex        =   2
      Top             =   645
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
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   3720
      Top             =   720
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
   Begin VB.Label Label1 
      Caption         =   "Mes / Año :"
      Height          =   255
      Left            =   1050
      TabIndex        =   1
      Top             =   195
      Width           =   795
   End
End
Attribute VB_Name = "frmProcesoConciliacionBancaria"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    dtpFecha = Date
End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            ProcesarConciliacionBancaria
        Case "CANCELAR"
            Unload Me
    End Select
End Sub

Private Sub ProcesarConciliacionBancaria()
On Error GoTo errorx
Dim sSql As String
Dim sAno As String
Dim sMes As String

sAno = Year(dtpFecha.Value)
sMes = StrZero(Month(dtpFecha.Value), 2)

sSql = "CN_Conciliacion_Generacion_Historico_Cheques '$','$'"
sSql = VBsprintf(sSql, sAno, sMes)
ExecuteCommandSQL cCONNECT, sSql


Mensaje KMESSAGE_INF_PROCESS_SATISFACTO
Unload Me
Exit Sub
errorx:
    errores err.Number

End Sub
