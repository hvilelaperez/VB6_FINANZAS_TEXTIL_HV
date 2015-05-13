VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.ocx"
Begin VB.Form frmShowFormConsulta 
   Caption         =   "Formulario Consulta"
   ClientHeight    =   9270
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   16020
   LinkTopic       =   "Form1"
   ScaleHeight     =   9270
   ScaleWidth      =   16020
   StartUpPosition =   2  'CenterScreen
   Begin TabDlg.SSTab SSTab1 
      Height          =   9135
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   15855
      _ExtentX        =   27966
      _ExtentY        =   16113
      _Version        =   393216
      Tabs            =   5
      TabsPerRow      =   5
      TabHeight       =   520
      TabCaption(0)   =   "DETALLE DE MOVIMIETO"
      TabPicture(0)   =   "frmShowFormConsulta.frx":0000
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Frame1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Frame4"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Frame2"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).ControlCount=   3
      TabCaption(1)   =   "CONSULTA POR MES"
      TabPicture(1)   =   "frmShowFormConsulta.frx":001C
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Frame5"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).Control(1)=   "Frame6"
      Tab(1).Control(1).Enabled=   0   'False
      Tab(1).Control(2)=   "FBBuscar"
      Tab(1).Control(2).Enabled=   0   'False
      Tab(1).Control(3)=   "Frame7"
      Tab(1).Control(3).Enabled=   0   'False
      Tab(1).ControlCount=   4
      TabCaption(2)   =   "VENTA DETALLADO LINEA-FAMILIA"
      TabPicture(2)   =   "frmShowFormConsulta.frx":0038
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "Frame3"
      Tab(2).Control(0).Enabled=   0   'False
      Tab(2).Control(1)=   "Frame8"
      Tab(2).Control(1).Enabled=   0   'False
      Tab(2).Control(2)=   "Frame9"
      Tab(2).Control(2).Enabled=   0   'False
      Tab(2).ControlCount=   3
      TabCaption(3)   =   "VENTAS DE CARTUCHERA"
      TabPicture(3)   =   "frmShowFormConsulta.frx":0054
      Tab(3).ControlEnabled=   0   'False
      Tab(3).Control(0)=   "Frame10"
      Tab(3).Control(0).Enabled=   0   'False
      Tab(3).Control(1)=   "Frame11(0)"
      Tab(3).Control(1).Enabled=   0   'False
      Tab(3).Control(2)=   "Frame12(0)"
      Tab(3).Control(2).Enabled=   0   'False
      Tab(3).ControlCount=   3
      TabCaption(4)   =   "STOCK ALMACENES Y MÓDULOS"
      TabPicture(4)   =   "frmShowFormConsulta.frx":0070
      Tab(4).ControlEnabled=   0   'False
      Tab(4).Control(0)=   "Frame11(1)"
      Tab(4).Control(0).Enabled=   0   'False
      Tab(4).Control(1)=   "Frame12(1)"
      Tab(4).Control(1).Enabled=   0   'False
      Tab(4).ControlCount=   2
      Begin VB.Frame Frame12 
         Caption         =   "BOTONES"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   8535
         Index           =   1
         Left            =   -60720
         TabIndex        =   33
         Top             =   360
         Width           =   1455
         Begin FunctionsButtons.FunctButt FunctButt4 
            Height          =   1710
            Left            =   120
            TabIndex        =   34
            Top             =   360
            Width           =   1200
            _ExtentX        =   2117
            _ExtentY        =   3016
            Custom          =   $"frmShowFormConsulta.frx":008C
            Orientacion     =   1
            Style           =   0
            Language        =   0
            TypeImageList   =   0
            ControlWidth    =   1155
            ControlHeigth   =   490
            ControlSeparator=   110
         End
      End
      Begin VB.Frame Frame11 
         Caption         =   "RESULTADO"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   8535
         Index           =   1
         Left            =   -74880
         TabIndex        =   32
         Top             =   360
         Width           =   14055
         Begin GridEX20.GridEX GEX_STOCKALMA 
            Height          =   8295
            Left            =   120
            TabIndex        =   37
            Top             =   240
            Width           =   13815
            _ExtentX        =   24368
            _ExtentY        =   14631
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            ScrollToolTipColumn=   ""
            ContScroll      =   -1  'True
            AllowEdit       =   0   'False
            GroupByBoxVisible=   0   'False
            ColumnHeaderHeight=   285
            IntProp1        =   0
            IntProp2        =   0
            IntProp7        =   0
            ColumnsCount    =   2
            Column(1)       =   "frmShowFormConsulta.frx":0171
            Column(2)       =   "frmShowFormConsulta.frx":0239
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmShowFormConsulta.frx":02DD
            FormatStyle(2)  =   "frmShowFormConsulta.frx":0415
            FormatStyle(3)  =   "frmShowFormConsulta.frx":04C5
            FormatStyle(4)  =   "frmShowFormConsulta.frx":0579
            FormatStyle(5)  =   "frmShowFormConsulta.frx":0651
            FormatStyle(6)  =   "frmShowFormConsulta.frx":0709
            ImageCount      =   0
            PrinterProperties=   "frmShowFormConsulta.frx":07E9
         End
      End
      Begin VB.Frame Frame12 
         Caption         =   "BOTONES"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   8535
         Index           =   0
         Left            =   -60720
         TabIndex        =   31
         Top             =   360
         Width           =   1455
         Begin FunctionsButtons.FunctButt FunctButt3 
            Height          =   1710
            Left            =   120
            TabIndex        =   35
            Top             =   360
            Width           =   1200
            _ExtentX        =   2117
            _ExtentY        =   3016
            Custom          =   $"frmShowFormConsulta.frx":09C1
            Orientacion     =   1
            Style           =   0
            Language        =   0
            TypeImageList   =   0
            ControlWidth    =   1155
            ControlHeigth   =   490
            ControlSeparator=   110
         End
      End
      Begin VB.Frame Frame11 
         Caption         =   "RESULTADO"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   7575
         Index           =   0
         Left            =   -74880
         TabIndex        =   30
         Top             =   1320
         Width           =   14055
         Begin GridEX20.GridEX grilla 
            Height          =   7050
            Left            =   120
            TabIndex        =   36
            Top             =   240
            Width           =   13755
            _ExtentX        =   24262
            _ExtentY        =   12435
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            ScrollToolTipColumn=   ""
            ContScroll      =   -1  'True
            AllowEdit       =   0   'False
            GroupByBoxVisible=   0   'False
            ColumnHeaderHeight=   285
            IntProp1        =   0
            IntProp2        =   0
            IntProp7        =   0
            ColumnsCount    =   2
            Column(1)       =   "frmShowFormConsulta.frx":0AB0
            Column(2)       =   "frmShowFormConsulta.frx":0B78
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmShowFormConsulta.frx":0C1C
            FormatStyle(2)  =   "frmShowFormConsulta.frx":0D54
            FormatStyle(3)  =   "frmShowFormConsulta.frx":0E04
            FormatStyle(4)  =   "frmShowFormConsulta.frx":0EB8
            FormatStyle(5)  =   "frmShowFormConsulta.frx":0F90
            FormatStyle(6)  =   "frmShowFormConsulta.frx":1048
            ImageCount      =   0
            PrinterProperties=   "frmShowFormConsulta.frx":1128
         End
      End
      Begin VB.Frame Frame10 
         Caption         =   "FILTRO"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   885
         Left            =   -74880
         TabIndex        =   27
         Top             =   360
         Width           =   14055
         Begin VB.TextBox txtanos 
            Height          =   285
            Left            =   960
            MaxLength       =   4
            TabIndex        =   28
            Top             =   360
            Width           =   855
         End
         Begin VB.Label Label3 
            Caption         =   "Año :"
            BeginProperty Font 
               Name            =   "Calibri"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   360
            TabIndex        =   29
            Top             =   375
            Width           =   1050
         End
      End
      Begin VB.Frame Frame9 
         Caption         =   "BOTONES"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   8535
         Left            =   -60720
         TabIndex        =   25
         Top             =   480
         Width           =   1455
         Begin FunctionsButtons.FunctButt FunctButt2 
            Height          =   1740
            Left            =   120
            TabIndex        =   26
            Top             =   360
            Width           =   1245
            _ExtentX        =   2196
            _ExtentY        =   3069
            Custom          =   $"frmShowFormConsulta.frx":1300
            Orientacion     =   1
            Style           =   0
            Language        =   0
            TypeImageList   =   0
            ControlWidth    =   1200
            ControlHeigth   =   500
            ControlSeparator=   110
         End
      End
      Begin VB.Frame Frame8 
         Caption         =   "RESULTADO"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   7575
         Left            =   -74880
         TabIndex        =   23
         Top             =   1440
         Width           =   14055
         Begin GridEX20.GridEX GridEX1 
            Height          =   7170
            Left            =   120
            TabIndex        =   24
            Top             =   240
            Width           =   13875
            _ExtentX        =   24474
            _ExtentY        =   12647
            Version         =   "2.0"
            AutomaticSort   =   -1  'True
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            ContScroll      =   -1  'True
            AllowEdit       =   0   'False
            GroupByBoxVisible=   0   'False
            ColumnHeaderHeight=   285
            IntProp1        =   0
            IntProp2        =   0
            IntProp7        =   0
            ColumnsCount    =   2
            Column(1)       =   "frmShowFormConsulta.frx":13EA
            Column(2)       =   "frmShowFormConsulta.frx":14B2
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmShowFormConsulta.frx":1556
            FormatStyle(2)  =   "frmShowFormConsulta.frx":168E
            FormatStyle(3)  =   "frmShowFormConsulta.frx":173E
            FormatStyle(4)  =   "frmShowFormConsulta.frx":17F2
            FormatStyle(5)  =   "frmShowFormConsulta.frx":18CA
            FormatStyle(6)  =   "frmShowFormConsulta.frx":1982
            ImageCount      =   0
            PrinterProperties=   "frmShowFormConsulta.frx":1A62
         End
      End
      Begin VB.Frame Frame7 
         Caption         =   "FILTRO"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   885
         Left            =   -74880
         TabIndex        =   20
         Top             =   480
         Width           =   14055
         Begin VB.TextBox txtano 
            Height          =   285
            Left            =   960
            MaxLength       =   4
            TabIndex        =   22
            Top             =   360
            Width           =   855
         End
         Begin VB.Label Label1 
            Caption         =   "Año :"
            BeginProperty Font 
               Name            =   "Calibri"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   360
            TabIndex        =   21
            Top             =   375
            Width           =   1050
         End
      End
      Begin FunctionsButtons.FunctButt FBBuscar 
         Height          =   1740
         Left            =   -60645
         TabIndex        =   6
         Top             =   795
         Width           =   1245
         _ExtentX        =   2196
         _ExtentY        =   3069
         Custom          =   $"frmShowFormConsulta.frx":1C3A
         Orientacion     =   1
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1200
         ControlHeigth   =   500
         ControlSeparator=   110
      End
      Begin VB.Frame Frame6 
         Caption         =   "BOTONES"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   8535
         Left            =   -60720
         TabIndex        =   19
         Top             =   480
         Width           =   1455
      End
      Begin VB.Frame Frame5 
         Caption         =   "RESULTADO"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   7575
         Left            =   -74880
         TabIndex        =   17
         Top             =   1440
         Width           =   14055
         Begin GridEX20.GridEX gexcon 
            Height          =   7050
            Left            =   120
            TabIndex        =   18
            Top             =   360
            Width           =   13815
            _ExtentX        =   24368
            _ExtentY        =   12435
            Version         =   "2.0"
            AutomaticSort   =   -1  'True
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            ContScroll      =   -1  'True
            AllowEdit       =   0   'False
            GroupByBoxVisible=   0   'False
            ColumnHeaderHeight=   285
            IntProp1        =   0
            IntProp2        =   0
            IntProp7        =   0
            ColumnsCount    =   2
            Column(1)       =   "frmShowFormConsulta.frx":1D25
            Column(2)       =   "frmShowFormConsulta.frx":1DED
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmShowFormConsulta.frx":1E91
            FormatStyle(2)  =   "frmShowFormConsulta.frx":1FC9
            FormatStyle(3)  =   "frmShowFormConsulta.frx":2079
            FormatStyle(4)  =   "frmShowFormConsulta.frx":212D
            FormatStyle(5)  =   "frmShowFormConsulta.frx":2205
            FormatStyle(6)  =   "frmShowFormConsulta.frx":22BD
            ImageCount      =   0
            PrinterProperties=   "frmShowFormConsulta.frx":239D
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "FILTRO"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   885
         Left            =   120
         TabIndex        =   13
         Top             =   490
         Width           =   14175
         Begin VB.OptionButton Option1 
            Caption         =   "VYD"
            Height          =   375
            Index           =   1
            Left            =   5640
            TabIndex        =   39
            Top             =   360
            Width           =   1455
         End
         Begin VB.OptionButton OptEmpresa 
            Caption         =   "SMART"
            Height          =   375
            Index           =   0
            Left            =   4320
            TabIndex        =   38
            Top             =   360
            Value           =   -1  'True
            Width           =   1455
         End
         Begin MSComCtl2.DTPicker dtpFecha 
            Height          =   315
            Left            =   1410
            TabIndex        =   14
            Top             =   360
            Width           =   1410
            _ExtentX        =   2487
            _ExtentY        =   556
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Calibri"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            CustomFormat    =   "MM / yyyy"
            Format          =   7405571
            CurrentDate     =   37543
         End
         Begin VB.Label Label2 
            Caption         =   "Mes / Año :"
            BeginProperty Font 
               Name            =   "Calibri"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   360
            TabIndex        =   15
            Top             =   375
            Width           =   1050
         End
      End
      Begin VB.Frame Frame4 
         Caption         =   "BOTONES"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   8535
         Left            =   14300
         TabIndex        =   12
         Top             =   480
         Width           =   1455
         Begin FunctionsButtons.FunctButt FunctButt1 
            Height          =   1740
            Left            =   120
            TabIndex        =   16
            Top             =   360
            Width           =   1200
            _ExtentX        =   2117
            _ExtentY        =   3069
            Custom          =   $"frmShowFormConsulta.frx":2575
            Orientacion     =   1
            Style           =   0
            Language        =   0
            TypeImageList   =   0
            ControlWidth    =   1155
            ControlHeigth   =   500
            ControlSeparator=   110
         End
      End
      Begin VB.Frame Frame3 
         Caption         =   "BUSQUEDA ENTRE RANGO DE FECHAS"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   975
         Left            =   -74880
         TabIndex        =   7
         Top             =   480
         Width           =   14055
         Begin MSComCtl2.DTPicker dtpInicio 
            Height          =   340
            Left            =   960
            TabIndex        =   8
            Top             =   360
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   609
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Calibri"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   7405569
            CurrentDate     =   41773
         End
         Begin MSComCtl2.DTPicker dtpFin 
            Height          =   340
            Left            =   3600
            TabIndex        =   9
            Top             =   360
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   609
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Calibri"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   7405569
            CurrentDate     =   41773
         End
         Begin VB.Label lblFin 
            AutoSize        =   -1  'True
            Caption         =   "HASTA :"
            BeginProperty Font 
               Name            =   "Calibri"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   2880
            TabIndex        =   11
            Top             =   465
            Width           =   600
         End
         Begin VB.Label lblInicio 
            AutoSize        =   -1  'True
            Caption         =   "DESDE :"
            BeginProperty Font 
               Name            =   "Calibri"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   240
            TabIndex        =   10
            Top             =   465
            Width           =   600
         End
      End
      Begin VB.Frame Frame1 
         Caption         =   "RESULTADO"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   7575
         Left            =   120
         TabIndex        =   1
         Top             =   1440
         Width           =   14175
         Begin VB.PictureBox FrmDetalle 
            Appearance      =   0  'Flat
            ForeColor       =   &H80000008&
            Height          =   4815
            Left            =   1800
            ScaleHeight     =   4785
            ScaleWidth      =   9945
            TabIndex        =   2
            Top             =   1320
            Visible         =   0   'False
            Width           =   9975
            Begin MSHierarchicalFlexGridLib.MSHFlexGrid MshCarga_Detalle 
               Height          =   4095
               Left            =   120
               TabIndex        =   3
               Top             =   480
               Width           =   9675
               _ExtentX        =   17066
               _ExtentY        =   7223
               _Version        =   393216
               Cols            =   20
               FixedCols       =   0
               FocusRect       =   0
               AllowUserResizing=   3
               Appearance      =   0
               _NumberOfBands  =   1
               _Band(0).Cols   =   20
            End
            Begin VB.Line Line1 
               BorderColor     =   &H80000006&
               X1              =   0
               X2              =   9960
               Y1              =   280
               Y2              =   280
            End
            Begin VB.Label LblSubTitulo 
               Alignment       =   2  'Center
               Caption         =   "DETALLE MOVIMIENTO"
               BeginProperty Font 
                  Name            =   "Tahoma"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   195
               Left            =   0
               TabIndex        =   4
               Top             =   60
               Width           =   9975
            End
         End
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid MshCarga 
            Height          =   7095
            Left            =   120
            TabIndex        =   5
            Top             =   360
            Width           =   13905
            _ExtentX        =   24527
            _ExtentY        =   12515
            _Version        =   393216
            Cols            =   20
            FixedCols       =   0
            FocusRect       =   0
            AllowUserResizing=   3
            Appearance      =   0
            _NumberOfBands  =   1
            _Band(0).Cols   =   20
         End
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   240
      Top             =   8640
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmShowFormConsulta"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rs As Recordset, X As Integer


Dim strSql As String
Dim rsx As New ADODB.Recordset
Dim rss As New ADODB.Recordset
Dim rstr As New ADODB.Recordset


Private Sub DG_EstCli_BeforeUpdate(ByVal Cancel As GridEX20.JSRetBoolean)

End Sub

Private Sub DTPicker1_CallbackKeyDown(ByVal KeyCode As Integer, ByVal Shift As Integer, ByVal CallbackField As String, CallbackDate As Date)

End Sub

Private Sub FBBuscar_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "BUSCAR"
          FORMATO_GRID
        
      
        Case "IMPRIMIR"
            Call Reporte
            
        Case "SALIRPORMES"
           Unload Me
    End Select
End Sub


Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
 Select Case ActionName
        Case "BUSCARCAR"
         Call FORMATO_GRID_VENTA_CARTUCHERA
        Case "IMPRIMIRCAR"
            Call ReportesVentas
        Case "SALIRCART"
            Unload Me
    End Select
End Sub

Private Sub FunctButt4_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
  Select Case ActionName
        Case "BUSCAR"
            Call CARGARGRILLA_RESUMEN_STOCK_TIENDA
        Case "IMPRIMIR"
            Call Reporte_RESUMEN_STOCK_TIENDA
        Case "SALIR"
           Unload Me
    End Select
End Sub

Private Sub Reporte_RESUMEN_STOCK_TIENDA()
On Error GoTo err:
Dim oo As Object
   Set oo = CreateObject("excel.application")
   oo.Workbooks.Open vRuta & "\RptResumenStockTienda.xlt"
   oo.Visible = True
   oo.DisplayAlerts = False
   oo.Run "Reporte", cCONNECT
   Set oo = Nothing
Exit Sub
err:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub Reporte()
On Error GoTo err:
Dim oo As Object
  
  If txtano.Text = "" Then
    MsgBox "Ingrese el Año a Consultar"
  Else

            strSql = "EXEC TI_RESUMEN_VENTAS_DETALLADO_POR_MES  '" & txtano.Text & "'"
            Set rsx = CargarRecordSetDesconectado(strSql, cCONNECT)
              
              
              If rsx.RecordCount > 0 Then
              
                  Set oo = CreateObject("excel.application")
              
                  oo.Workbooks.Open vRuta & "\RptdeVentas_Smart.xlt"
                  oo.Visible = True
                  oo.DisplayAlerts = False
                  oo.Run "Reporte", rsx
                  
                  Set oo = Nothing
              
              Else
                  Call MsgBox("No hay datos para mostrar", vbInformation, "Mensaje")
              End If
              
End If
Exit Sub
err:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Private Sub Form_Load()
    FrmDetalle.Top = 1200: FrmDetalle.Left = 1200
    FrmDetalle.Height = 4815: FrmDetalle.Width = 9975
        
    dtpFecha.Value = Date
    'DTPfechas.Value = Date
    OptEmpresa(0).Value = True
    
    Call Actualizar
    
    'Framconxmes.Visible = False
    
    
    
    If MshCarga.TextMatrix(0, MshCarga.Cols - 1) = "Nivel_Detalle_SP" Then
       MshCarga.ColWidth(MshCarga.Cols - 1) = 0
    End If
    

    
    
     'SSTab1.Tabs = 1
    dtpInicio.Value = Date - 30
    dtpFin.Value = Date
    
End Sub
Private Sub Formato_Maestro()
With MshCarga
    .ColAlignmentFixed = 5: .ColAlignment(0) = 4
    For X = 1 To .Cols - 1
        .ColWidth(X) = 1030
    Next
    If .Rows > 25 Then .ColWidth(0) = 980 Else .ColWidth(0) = 1240

End With
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
  Select Case ActionName
         Case "ACTUALIZAR"
            Call Actualizar
         Case "EXCEL"
            If MshCarga.TextMatrix(0, 0) = "" Then Exit Sub
            Call Excel
         Case "SALIR"
             Unload Me
End Select
End Sub

Private Sub Actualizar()
On Error GoTo dprDepurar

Dim sSQl As String
MshCarga.Rows = 2: MshCarga.Clear

If Me.OptEmpresa(0).Value = True Then
sSQl = "exec TI_Query " & dtpFecha.Year & ", " & dtpFecha.Month & ""
Else
sSQl = "exec sp_venta_vyd " & dtpFecha.Year & ", " & dtpFecha.Month & ""
End If


Set rs = New Recordset
rs.Open sSQl, cCONNECT, 3, 1
Set MshCarga.DataSource = rs

Call Formato_Maestro

Exit Sub

dprDepurar:

errores err.Number
End Sub

Public Sub CARGARGRILLA_RESUMEN_STOCK_TIENDA()

Dim strSql  As String
    
    strSql = "EXEC TI_RESUMEN_STOCK_TIENDA"
    Set GEX_STOCKALMA.ADORecordset = CargarRecordSetDesconectado(strSql, cCONNECT)
'    GridEX1.Columns("suc_nombres").Width = 900
'    GridEX1.Columns("FECHA").Width = 1500
'    GridEX1.Columns("CODIGO").Width = 2000
'    GridEX1.Columns("DESCRIPCION").Width = 2000
'    GridEX1.Columns("LINEA").Width = 2000
'    GridEX1.Columns("FAMILIA").Width = 2000
'    GridEX1.Columns("TELA").Width = 2000
'    GridEX1.Columns("PROVEEDOR").Width = 2000
'    GridEX1.Columns("P.COSTO").Width = 2000
'    GridEX1.Columns("P. ORIGINAL").Width = 2000
'    GridEX1.Columns("P.VENTA").Width = 2000
'    GridEX1.Columns("CANTIDAD").Width = 2000
'    GridEX1.Columns("SUB TOTAL").Width = 2000
'    GridEX1.Columns("IMPORTE SIN IGV").Width = 2000
'    GridEX1.Columns("TOTAL VENTA").Width = 2000

End Sub

Public Sub FORMATO_GRID_DET()
Dim strSql  As String
    
     If dtpInicio.Value > dtpFin.Value Then
         MsgBox "La Fecha Fin no puede ser mayor a la Fecha Inicio", vbInformation, "Información"
         Exit Sub
    End If
    
    
    strSql = "EXEC TI_RESUMEN_VENTA_ARTICULO  '" & dtpInicio & "','" & dtpFin & "'"
    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSql, cCONNECT)
   
   
   
    GridEX1.Columns("suc_nombres").Width = 900
    GridEX1.Columns("FECHA").Width = 1500
    GridEX1.Columns("CODIGO").Width = 2000
    GridEX1.Columns("DESCRIPCION").Width = 2000
    GridEX1.Columns("LINEA").Width = 2000
    GridEX1.Columns("FAMILIA").Width = 2000
    GridEX1.Columns("TELA").Width = 2000
    GridEX1.Columns("PROVEEDOR").Width = 2000
    GridEX1.Columns("P.COSTO").Width = 2000
    GridEX1.Columns("P. ORIGINAL").Width = 2000
    GridEX1.Columns("P.VENTA").Width = 2000
    GridEX1.Columns("CANTIDAD").Width = 2000
    GridEX1.Columns("SUB TOTAL").Width = 2000
    GridEX1.Columns("IMPORTE SIN IGV").Width = 2000
    GridEX1.Columns("TOTAL VENTA").Width = 2000
   


    GridEX1.Columns("suc_nombres").Caption = "NOMBRES"
    GridEX1.Columns("FECHA").Caption = "FECHA"
    GridEX1.Columns("CODIGO").Caption = "CODIGO"
    GridEX1.Columns("DESCRIPCION").Caption = "DESCRIPCION"
    GridEX1.Columns("LINEA").Caption = "LINEA"
    GridEX1.Columns("FAMILIA").Caption = "FAMILIA"
    GridEX1.Columns("TELA").Caption = "TELA"
    GridEX1.Columns("PROVEEDOR").Caption = "PROVEEDOR"
    GridEX1.Columns("P.COSTO").Caption = "P. COSTO"
    GridEX1.Columns("P. ORIGINAL").Caption = "P. ORIGINAL"
    GridEX1.Columns("P.VENTA").Caption = "P. VENTA"
    GridEX1.Columns("CANTIDAD").Caption = "CANTIDAD"
    GridEX1.Columns("SUB TOTAL").Caption = "SUB TOTAL"
    GridEX1.Columns("IMPORTE SIN IGV").Caption = "IMPORTE SIN IGV"
    GridEX1.Columns("TOTAL VENTA").Caption = "TOTAL VENTA"


    
   
    


End Sub


Public Sub FORMATO_GRID()
Dim strSql  As String
Dim i As Long

  If txtano.Text = "" Then
    MsgBox "Ingrese el Año a Consultar"
  Else
  
    
    strSql = "EXEC TI_RESUMEN_VENTAS_DETALLADO_POR_MES  '" & txtano.Text & "'"
    Set gexcon.ADORecordset = CargarRecordSetDesconectado(strSql, cCONNECT)
    
'     Framconxmes.Visible = True
'
'    ProgressBar1.Max = 100
'    For i = 0 To ProgressBar1.Max
'        ProgressBar1.Value = i
'        Lblcarga = CLng((ProgressBar1.Value * 100) / ProgressBar1.Max) & " %"
        
    gexcon.Columns("TIPO").Width = 900
    gexcon.Columns("ALM_NOMBRES").Width = 1500
    gexcon.Columns("ENERO_CANTIDAD").Width = 2000
    gexcon.Columns("ENERO_SIN_IGV").Width = 2000
    gexcon.Columns("ENERO_CON_IGV").Width = 2000
    gexcon.Columns("FEBRERO_CANTIDAD").Width = 2000
    gexcon.Columns("FEBRERO_SIN_IGV").Width = 2000
    gexcon.Columns("FEBRERO_CON_IGV").Width = 2000

    gexcon.Columns("MARZO_CANTIDAD").Width = 2000
    gexcon.Columns("MARZO_SIN_IGV").Width = 2000
    gexcon.Columns("MARZO_CON_IGV").Width = 2000
    gexcon.Columns("ABRIL_CANTIDAD").Width = 2000
    gexcon.Columns("ABRIL_SIN_IGV").Width = 2000
    gexcon.Columns("ABRIL_CON_IGV").Width = 2000
    gexcon.Columns("MAYO_CANTIDAD").Width = 2000
    gexcon.Columns("MAYO_SIN_IGV").Width = 2000
    gexcon.Columns("MAYO_CON_IGV").Width = 2000
    gexcon.Columns("JUNIO_CANTIDAD").Width = 2000
    gexcon.Columns("JUNIO_SIN_IGV").Width = 2000
    gexcon.Columns("JUNIO_CON_IGV").Width = 2000
    gexcon.Columns("JULIO_CANTIDAD").Width = 2000
    gexcon.Columns("JULIO_SIN_IGV").Width = 2000
    gexcon.Columns("JULIO_CON_IGV").Width = 2000
    gexcon.Columns("AGOSTO_CANTIDAD").Width = 2000
    gexcon.Columns("AGOSTO_SIN_IGV").Width = 2000
    gexcon.Columns("AGOSTO_CON_IGV").Width = 2000
    gexcon.Columns("SEPTIEMBRE_CANTIDAD").Width = 2000
    gexcon.Columns("SEPTIEMBRE_SIN_IGV").Width = 2000
    gexcon.Columns("SEPTIEMBRE_CON_IGV").Width = 2000
    gexcon.Columns("OCTUBRE_CANTIDAD").Width = 2000
    gexcon.Columns("OCTUBRE_SIN_IGV").Width = 2000
    gexcon.Columns("OCTUBRE_CON_IGV").Width = 2000
    gexcon.Columns("NOVIEMBRE_CANTIDAD").Width = 2000
    gexcon.Columns("NOVIEMBRE_SIN_IGV").Width = 2000
    gexcon.Columns("NOVIEMBRE_CON_IGV").Width = 2000
    gexcon.Columns("DICIEMBRE_CANTIDAD").Width = 2000
    gexcon.Columns("DICIEMBRE_SIN_IGV").Width = 2000
    gexcon.Columns("DICIEMBRE_CON_IGV").Width = 2000


    gexcon.Columns("TIPO").Caption = "TIPO"
    gexcon.Columns("ALM_NOMBRES").Caption = "ALM NOMBRES"
    gexcon.Columns("ENERO_CANTIDAD").Caption = "ENERO CANTIDAD"
    gexcon.Columns("ENERO_SIN_IGV").Caption = "ENERO SIN IGV"
    gexcon.Columns("ENERO_CON_IGV").Caption = "ENERO CON IGV"
    gexcon.Columns("FEBRERO_CANTIDAD").Caption = "FEBRERO CANTIDAD"
    gexcon.Columns("FEBRERO_SIN_IGV").Caption = "FEBRERO SIN IGV"
    gexcon.Columns("FEBRERO_CON_IGV").Caption = "FEBRERO CON IGV"

    gexcon.Columns("MARZO_CANTIDAD").Caption = "MARZO CANTIDAD"
    gexcon.Columns("MARZO_SIN_IGV").Caption = "MARZO SIN IGV"
    gexcon.Columns("MARZO_CON_IGV").Caption = "MARZO CON IGV"
    gexcon.Columns("ABRIL_CANTIDAD").Caption = "ABRIL CANTIDAD"
    gexcon.Columns("ABRIL_SIN_IGV").Caption = "ABRIL SIN IGV"
    gexcon.Columns("ABRIL_CON_IGV").Caption = "ABRIL CON IGV"
    gexcon.Columns("MAYO_CANTIDAD").Caption = "MAYO CANTIDAD"
    gexcon.Columns("MAYO_SIN_IGV").Caption = "MAYO SIN IGV"
    gexcon.Columns("MAYO_CON_IGV").Caption = "MAYO CON IGV"
    gexcon.Columns("JUNIO_CANTIDAD").Caption = "JUNIO_CANTIDAD"
    gexcon.Columns("JUNIO_SIN_IGV").Caption = "JUNIO SIN IGV"
    gexcon.Columns("JUNIO_CON_IGV").Caption = "JUNIO CON IGV"
    gexcon.Columns("JULIO_CANTIDAD").Caption = "JULIO CANTIDAD"
    gexcon.Columns("JULIO_SIN_IGV").Caption = "JULION SIN IGV"
    gexcon.Columns("JULIO_CON_IGV").Caption = "JULION CON IGV"
    gexcon.Columns("AGOSTO_CANTIDAD").Caption = "AGOSTO CANTIDAD"
    gexcon.Columns("AGOSTO_SIN_IGV").Caption = "AGOSTO SIN IGV"
    gexcon.Columns("AGOSTO_CON_IGV").Caption = "AGOSTO CON IGV"
    gexcon.Columns("SEPTIEMBRE_CANTIDAD").Caption = "SEPTIEMBRE CANTIDAD"
    gexcon.Columns("SEPTIEMBRE_SIN_IGV").Caption = "SEPTIEMBRE SIN IGV"
    gexcon.Columns("SEPTIEMBRE_CON_IGV").Caption = "SEPTIEMBRE CON IGV"
    gexcon.Columns("OCTUBRE_CANTIDAD").Caption = "OCTUBRE CANTIDAD"
    gexcon.Columns("OCTUBRE_SIN_IGV").Caption = "OCTUBRE SIN IGV"
    gexcon.Columns("OCTUBRE_CON_IGV").Caption = "OCTUBRE CON IGV"
    gexcon.Columns("NOVIEMBRE_CANTIDAD").Caption = "NOVIEMBRE CANTIDAD"
    gexcon.Columns("NOVIEMBRE_SIN_IGV").Caption = "NOVIEMBRE SIN IGV"
    gexcon.Columns("NOVIEMBRE_CON_IGV").Caption = "NOVIEMBRE CON IGV"
    gexcon.Columns("DICIEMBRE_CANTIDAD").Caption = "DICIEMBRE CANTIDAD"
    gexcon.Columns("DICIEMBRE_SIN_IGV").Caption = "DICIEMBRE SIN IGV"
    gexcon.Columns("DICIEMBRE_CON_IGV").Caption = "DICIEMBRE CON IGV"
   
    

'    DoEvents
'    Next
'
'    Framconxmes.Visible = False
    
    End If
End Sub
Private Sub Cargar_Detalle()
On Error GoTo dprDepurar

If Me.OptEmpresa(0).Value = True Then

    Dim sSQl As String
    
    MshCarga_Detalle.Rows = 2: MshCarga_Detalle.Clear
    sSQl = "exec TI_Query_Tienda_Detalle_Fecha " & dtpFecha.Year & ", " & dtpFecha.Month & ",'" & MshCarga.TextMatrix(0, MshCarga.Col) & "', '" & MshCarga.TextMatrix(MshCarga.Row, 0) & "' "
    
    Set rs = New Recordset
    rs.Open sSQl, cCONNECT, 3, 1
    Set MshCarga_Detalle.DataSource = rs
    
    
    LblSubTitulo.Caption = UCase("DETALLE " & IIf(UCase(MshCarga.TextMatrix(0, MshCarga.Col)) = "TOTAL", "", "TIENDA") & " " & MshCarga.TextMatrix(0, MshCarga.Col) & " - FECHA MOV. " & MshCarga.TextMatrix(MshCarga.Row, 0))
    If MshCarga_Detalle.Rows > 1 Then FrmDetalle.Visible = True: MshCarga_Detalle.SetFocus
    
End If
Exit Sub

dprDepurar:

errores err.Number
End Sub
Private Sub Excel()
On Error GoTo Errox
Dim sSQl As String
Dim oo As Object
Dim Ruta As String

    Ruta = vRuta & "\Rpt_Reporte.xlt"
    
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    
    If Me.OptEmpresa(0).Value = True Then
        oo.Run "Reporte", cCONNECT, "exec TI_Query " & dtpFecha.Year & ", " & dtpFecha.Month & ""
    Else
        oo.Run "Reporte", cCONNECT, "exec sp_venta_vyd " & dtpFecha.Year & ", " & dtpFecha.Month & ""
    End If

    Set oo = Nothing
    
    Exit Sub
Errox:
    errores err.Number
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "BUSCARV"
          FORMATO_GRID_DET
      
        Case "IMPRIMIRV"
            Call Reportes
            
        Case "&SALIRVD"
              Unload Me
    End Select
End Sub
Private Sub Reportes()
On Error GoTo err:
Dim oo As Object
   
    If dtpInicio.Value > dtpFin.Value Then
         MsgBox "La Fecha Fin no puede ser mayor a la Fecha Inicio", vbInformation, "Información"
         Exit Sub
    End If
    
    
    strSql = "EXEC TI_RESUMEN_VENTA_ARTICULO  '" & dtpInicio & "','" & dtpFin & "'"
    Set rss = CargarRecordSetDesconectado(strSql, cCONNECT)
    
    
    If rss.RecordCount > 0 Then
    
        Set oo = CreateObject("excel.application")
    
        oo.Workbooks.Open vRuta & "\RptdeVentas_detallado_Smart.xlt"
        oo.Visible = True
        oo.DisplayAlerts = False
        oo.Run "Reportes", rss
        
        Set oo = Nothing
    
    Else
        Call MsgBox("No hay datos para mostrar", vbInformation, "Mensaje")
    End If

Exit Sub
err:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub
Private Sub ReportesVentas()
On Error GoTo err:
Dim oo As Object
   
  If txtanos.Text = "" Then
    MsgBox "Ingrese el Año a Consultar"
  Else
    
            strSql = "EXEC ti_resumen_ventas_cartuchera  '" & txtanos.Text & "'"
            Set rstr = CargarRecordSetDesconectado(strSql, cCONNECT)
            
            
            If rstr.RecordCount > 0 Then
            
                Set oo = CreateObject("excel.application")
            
                oo.Workbooks.Open vRuta & "\RptResumenVentaCartuchera.xlt"
                oo.Visible = True
                oo.DisplayAlerts = False
                oo.Run "ReportesVentas", rstr, dtpFecha.Year
                
                Set oo = Nothing
            
            Else
                Call MsgBox("No hay datos para mostrar", vbInformation, "Mensaje")
            End If
            
    End If

Exit Sub
err:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub
 
Public Sub FORMATO_GRID_VENTA_CARTUCHERA()
Dim strSql  As String
      
  If txtanos.Text = "" Then
    MsgBox "Ingrese el Año a Consultar"
  Else
      
                strSql = "EXEC ti_resumen_ventas_cartuchera  '" & txtanos.Text & "'"
               ' Set GridEX.ADORecordset = CargarRecordSetDesconectado(strSql, cCONNECT)
              '   set grilla.ClearFields
                 
                 Set grilla.ADORecordset = CargarRecordSetDesconectado(strSql, cCONNECT)
                
                
                grilla.Columns("c_obse_vent").Width = 3500
                grilla.Columns("3 MARZO").Width = 1500
                grilla.Columns("4 ABRIL").Width = 1500
            
                grilla.Columns("c_obse_vent").Caption = "NOMBRES"
                grilla.Columns("3 MARZO").Caption = "MARZO"
                grilla.Columns("4 ABRIL").Caption = "ABRIL"
 End If
   
End Sub


Private Sub MshCarga_DblClick()
    Call MshCarga_KeyPress(13)
End Sub

Private Sub MshCarga_Detalle_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 27 Then FrmDetalle.Visible = False: MshCarga.SetFocus
End Sub

Private Sub MshCarga_KeyPress(KeyAscii As Integer)
With MshCarga
    If KeyAscii = 13 And .Col > 0 Then
       Call Cargar_Detalle
    End If
End With
End Sub


Private Sub txtano_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        FBBuscar.SetFocus
    Else
        Call SoloNumeros(txtano, KeyAscii, False)
    End If
End Sub

Private Sub txtanos_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
        FunctButt3.SetFocus
    Else
        Call SoloNumeros(txtanos, KeyAscii, False)
    End If
End Sub
