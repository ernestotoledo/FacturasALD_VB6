VERSION 5.00
Object = "{E2D000D0-2DA1-11D2-B358-00104B59D73D}#1.0#0"; "titext8.ocx"
Object = "{0AFE7BE0-11B7-4A3E-978D-D4501E9A57FE}#1.0#0"; "c1sizer.ocx"
Object = "{A49CE0E0-C0F9-11D2-B0EA-00A024695830}#1.0#0"; "tidate8.ocx"
Object = "{562E3E04-2C31-4ECE-83F4-4017EEE51D40}#8.0#0"; "todg8.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{A1FF59A3-0995-11CF-B3E8-00608C82AA8D}#1.6#0"; "PIXEZOCX.OCX"
Object = "{FD1D2C84-4E8F-44D5-B4CB-18C9D294828C}#1.17#0"; "axidoc.ocx"
Object = "{C290C003-1BC6-46B7-8CA0-341CBA78B6EA}#1.1#0"; "axview.ocx"
Object = "{248DD890-BB45-11CF-9ABC-0080C7E7B78D}#1.0#0"; "MSWINSCK.OCX"
Begin VB.Form FrmFacturas 
   Caption         =   "Carga de Facturas ALD"
   ClientHeight    =   10845
   ClientLeft      =   75
   ClientTop       =   345
   ClientWidth     =   17160
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "Form1.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   10845
   ScaleWidth      =   17160
   Begin VB.CommandButton CmdAltaCondEco 
      Height          =   400
      Left            =   4275
      Picture         =   "Form1.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   200
      ToolTipText     =   "Gestión de las Condiciones Económicas"
      Top             =   90
      Width           =   400
   End
   Begin VB.Frame FraCondEco 
      Caption         =   "Condiciones Económicas Seleccionadas"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2310
      Left            =   135
      TabIndex        =   182
      Top             =   8370
      Visible         =   0   'False
      Width           =   4470
      Begin VB.TextBox TxtMOCarro 
         Height          =   285
         Left            =   1035
         TabIndex        =   189
         Top             =   315
         Width           =   915
      End
      Begin VB.TextBox TxtMarca 
         Height          =   285
         Left            =   2340
         TabIndex        =   188
         Top             =   1080
         Width           =   1410
      End
      Begin VB.TextBox TxtFechaDto2 
         Height          =   285
         Left            =   1035
         TabIndex        =   187
         Top             =   1890
         Width           =   915
      End
      Begin VB.TextBox TxtDtoMat 
         Height          =   285
         Left            =   1035
         TabIndex        =   186
         Top             =   1575
         Width           =   915
      End
      Begin VB.TextBox TxtFechaDto1 
         Height          =   285
         Left            =   1035
         TabIndex        =   185
         Top             =   1260
         Width           =   915
      End
      Begin VB.TextBox TxtDtoMO 
         Height          =   285
         Left            =   1035
         TabIndex        =   184
         Top             =   945
         Width           =   915
      End
      Begin VB.TextBox TxtFechaMO 
         Height          =   285
         Left            =   1035
         TabIndex        =   183
         Top             =   630
         Width           =   915
      End
      Begin VB.Label Label43 
         Caption         =   "S"
         BeginProperty Font 
            Name            =   "Wingdings 2"
            Size            =   18
            Charset         =   2
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   4050
         TabIndex        =   197
         Top             =   135
         Width           =   330
      End
      Begin VB.Label Label44 
         Caption         =   "Mo.Carro"
         Height          =   240
         Left            =   270
         TabIndex        =   196
         Top             =   360
         Width           =   960
      End
      Begin VB.Label Label45 
         Caption         =   "Fecha Mo"
         Height          =   240
         Left            =   270
         TabIndex        =   195
         Top             =   675
         Width           =   960
      End
      Begin VB.Label Label46 
         Caption         =   "Dto. Mo"
         Height          =   240
         Left            =   270
         TabIndex        =   194
         Top             =   990
         Width           =   960
      End
      Begin VB.Label Label47 
         Caption         =   "Fecha Dto"
         Height          =   240
         Left            =   270
         TabIndex        =   193
         Top             =   1305
         Width           =   960
      End
      Begin VB.Label Label48 
         Caption         =   "Dto. Mat"
         Height          =   240
         Left            =   270
         TabIndex        =   192
         Top             =   1620
         Width           =   960
      End
      Begin VB.Label Label49 
         Caption         =   "Fecha Dto"
         Height          =   240
         Left            =   270
         TabIndex        =   191
         Top             =   1935
         Width           =   960
      End
      Begin VB.Label Label50 
         Caption         =   "MARCA"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   330
         Left            =   2340
         TabIndex        =   190
         Top             =   855
         Width           =   1095
      End
   End
   Begin PixezocxLib.PixEzImage Imagen1 
      Height          =   870
      Left            =   15615
      TabIndex        =   134
      Top             =   4545
      Visible         =   0   'False
      Width           =   735
      _Version        =   65542
      _ExtentX        =   1296
      _ExtentY        =   1535
      _StockProps     =   100
      TAG_ENV_ANNOTATIONVERSION=   2
      TAG_OPEN_DIR    =   ""
      TAG_OPEN_SCHEMA =   ""
      TAG_OPEN_EXT    =   ""
      TAG_OPEN_ROOT   =   ""
      TAG_OPEN_DETECTSCHEMA=   1
      TAG_OPEN_FILENAMES=   ""
      TAG_WINDOW_CURPAGE=   0
      PIXEZ_SELECT    =   ""
      TAG_BORDER_COLOR_BG=   6579300
      TAG_BORDER_COLOR_ENVFOCUS=   254
      TAG_BORDER_COLOR_WINFOCUS=   16711422
      TAG_BRIGHTNESS  =   128
      TAG_CONTRAST    =   128
      TAG_BLUEBRIGHTNESS=   128
      TAG_BLUECONTRAST=   128
      TAG_GREENBRIGHTNESS=   128
      TAG_GREENCONTRAST=   128
      TAG_REDBRIGHTNESS=   128
      TAG_REDCONTRAST =   128
      TAG_DOC_OPENATTRIBUTE=   66
      TAG_FILLORDER   =   1
      TAG_HFLIP       =   0
      TAG_PAN_HEIGHT  =   0
      TAG_PAN_WIDTH   =   0
      TAG_PAN_XPOS    =   0
      TAG_PAN_YPOS    =   0
      TAG_PAN_SCALING =   4
      TAG_PAN_TITLE   =   "Ventana de panoramizar"
      TAG_PAN_SHOW    =   0
      TAG_ONE_ACCELMODE=   0
      TAG_ONE_ACTION_CLOCKWISE=   35
      TAG_ONE_ACTION_CTRCLOCKWISE=   3
      TAG_ONE_ACTION_DEFINEREG=   64
      TAG_ONE_ACTION_DEFINEREGASPECT=   64
      TAG_ONE_ACTION_PAN=   1
      TAG_ONE_ACTION_SWITCHTOTREE=   64
      TAG_ONE_ACTION_ZOOMINREG=   64
      TAG_ONE_ACTION_ZOOMINREGASPECT=   64
      TAG_ONE_ACTION_ZOOMOUTCORNER=   44
      TAG_ONE_ACTION_CONTEXTMENU=   32
      TAG_ONE_ACTION_ANNOTATIONITEMTRIGGER=   12
      TAG_ONE_ACTION_ANNOTATIONMODEACTION=   0
      TAG_ONE_ACTION_ANNOTATIONMODEACTIONASP=   64
      TAG_ONE_SCROLLBARS=   2
      TAG_ONE_SETTINGS_RANGE=   0
      TAG_ONE_MOUSEOPTION=   0
      TAG_ORIENTATION =   1
      TAG_OVERSCAN    =   0
      TAG_PHOTOMETRICINTERPRETATION=   0
      TAG_PRINT_COLLATE=   1
      TAG_PRINT_COPIES=   1
      TAG_PRINT_DEVICENO=   0
      TAG_PRINT_DEVNAME1=   ""
      TAG_PRINT_DEVNAME2=   ""
      TAG_PRINT_RANGEMODE=   0
      TAG_PRINT_REGION=   0
      TAG_PRINT_SCALE =   0
      TAG_PRINT_SHOWDLG=   0
      TAG_REGION_COUNT=   0
      TAG_REGION_MODE =   0
      TAG_ROTATION    =   1
      TAG_SCALING     =   4
      TAG_DITHER      =   1
      TAG_VIEWASGRAY  =   0
      TAG_SCALE_X     =   1
      TAG_SCALE_Y     =   1
      TAG_SCAN_ALLOW_TURNOVER=   0
      TAG_SCAN_COLORFORMAT=   0
      TAG_SCAN_COMPRESSION=   4
      TAG_SCAN_CURPAGE=   0
      TAG_SCAN_DISPLAYPAGE=   0
      TAG_SCAN_DIR    =   ""
      TAG_SCAN_DUPLEX =   0
      TAG_SCAN_EXT    =   ""
      TAG_SCAN_FILENAME=   ""
      TAG_SCAN_INSERTMODE=   1
      TAG_SCAN_SCHEMA =   ""
      TAG_SCAN_WARNOVERWRITE=   0
      TAG_SCAN_MULTIPAGE=   1
      TAG_SCAN_USESCHEMA=   0
      TAG_SCAN_MAXPAGES=   -1
      TAG_SCAN_ORIENTATION=   1
      TAG_SCAN_PACK   =   196608
      TAG_SCAN_PRECEDENCE=   1
      TAG_SCAN_ROOT   =   ""
      TAG_SCAN_USELONGNAMES=   0
      TAG_SAVE_MERGEANNOTATIONS=   0
      TAG_SAVE_COLORFORMAT=   8388608
      TAG_SAVE_COMPRESSION=   4
      TAG_SAVE_DIR    =   ""
      TAG_SAVE_EXT    =   ""
      TAG_SAVE_FILENAME=   ""
      TAG_SAVE_ORIENTATION=   1
      TAG_SAVE_PACK   =   196608
      TAG_SAVE_PRECEDENCE=   1
      TAG_SAVE_RANGESTR=   ""
      TAG_SAVE_ROOT   =   ""
      TAG_SAVE_WARNOVERWRITE=   0
      TAG_SAVE_MULTIPAGE=   1
      TAG_SAVE_USESCHEMA=   0
      TAG_SAVE_USELONGNAMES=   0
      TAG_THRESH_X    =   0
      TAG_THRESH_Y    =   0
      TAG_TREE_COLOR_BG=   8421504
      TAG_TREE_COLOR_NODETEXT=   0
      TAG_TREE_COLOR_NODESELTEXT=   16777215
      TAG_TREE_COLOR_THUMBTEXT=   0
      TAG_TREE_COLOR_THUMBSELTEXT=   16777215
      TAG_TREE_COLOR_LINE=   0
      TAG_TREE_THUMBSTYLE=   528
      TAG_TREE_UIFLAGS=   1280
      TAG_WINDOW_STYLE=   0
      TAG_XPOSITION   =   0
      TAG_YPOSITION   =   0
      TAG_INVERT      =   0
      TAG_SCAN_SCANROT=   0
      TAG_SCAN_AUTOCOLORFORMAT=   0
      TAG_TREE_cxTHUMBNAIL=   34
      TAG_TREE_cxTHUMBCELL=   52
      TAG_TREE_cyTHUMBNAIL=   44
      TAG_TREE_cyTHUMBLINE=   72
      TAG_SAVE_PROGRESSMODE=   0
   End
   Begin VB.CommandButton Command5 
      DownPicture     =   "Form1.frx":07CB
      Height          =   375
      Left            =   15795
      Picture         =   "Form1.frx":0B0D
      Style           =   1  'Graphical
      TabIndex        =   169
      Top             =   90
      Width           =   375
   End
   Begin VB.CommandButton CmdHerramientas 
      Height          =   400
      Left            =   3825
      Style           =   1  'Graphical
      TabIndex        =   167
      ToolTipText     =   "Herramientas del Administrador"
      Top             =   90
      Width           =   400
   End
   Begin VB.CommandButton Command4 
      Height          =   400
      Left            =   2205
      Picture         =   "Form1.frx":0E4F
      Style           =   1  'Graphical
      TabIndex        =   162
      ToolTipText     =   "Cambiar Clave"
      Top             =   90
      Width           =   400
   End
   Begin VB.CommandButton CmdDesbloquear 
      Height          =   400
      Left            =   1800
      Picture         =   "Form1.frx":12CB
      Style           =   1  'Graphical
      TabIndex        =   161
      ToolTipText     =   "Desbloquear Tablas"
      Top             =   90
      Width           =   400
   End
   Begin MSWinsockLib.Winsock Winsock1 
      Left            =   540
      Top             =   510
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   393216
   End
   Begin VB.Frame Frame4 
      Height          =   670
      Left            =   5445
      TabIndex        =   137
      Top             =   0
      Visible         =   0   'False
      Width           =   4185
      Begin VB.CommandButton CmdAgregarImagen 
         Enabled         =   0   'False
         Height          =   525
         Left            =   3675
         Picture         =   "Form1.frx":16E0
         Style           =   1  'Graphical
         TabIndex        =   150
         ToolTipText     =   "Agregar imagen a una Factura"
         Top             =   120
         Width           =   435
      End
      Begin VB.CommandButton CmdBorraTodo 
         Height          =   525
         Left            =   3225
         Picture         =   "Form1.frx":182A
         Style           =   1  'Graphical
         TabIndex        =   148
         ToolTipText     =   "Borrar todas las Imagenes de esta Factura"
         Top             =   120
         Width           =   435
      End
      Begin VB.CommandButton CmdBorraUna 
         Height          =   525
         Left            =   2745
         Picture         =   "Form1.frx":1974
         Style           =   1  'Graphical
         TabIndex        =   147
         ToolTipText     =   "Borrar esta Imagen"
         Top             =   135
         Width           =   435
      End
      Begin VB.CommandButton CmdMasv 
         Height          =   525
         Left            =   2190
         Picture         =   "Form1.frx":1ABE
         Style           =   1  'Graphical
         TabIndex        =   139
         Top             =   120
         Width           =   435
      End
      Begin VB.CommandButton CmdMenos 
         Height          =   525
         Left            =   0
         Picture         =   "Form1.frx":1F00
         Style           =   1  'Graphical
         TabIndex        =   138
         Top             =   120
         Width           =   435
      End
      Begin VB.Label lblpag3 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1665
         TabIndex        =   142
         Top             =   180
         Width           =   495
      End
      Begin VB.Label Label38 
         Alignment       =   2  'Center
         Caption         =   "de"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1110
         TabIndex        =   141
         Top             =   180
         Width           =   495
      End
      Begin VB.Label lblpag1 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   525
         TabIndex        =   140
         Top             =   180
         Width           =   495
      End
   End
   Begin AxIDOC.scnIDOC IDOC 
      Height          =   135
      Left            =   0
      TabIndex        =   132
      Top             =   480
      Visible         =   0   'False
      Width           =   375
      _ExtentX        =   661
      _ExtentY        =   238
   End
   Begin VB.CommandButton CmdAyuda 
      Height          =   400
      Index           =   1
      Left            =   2610
      Picture         =   "Form1.frx":2342
      Style           =   1  'Graphical
      TabIndex        =   102
      ToolTipText     =   "Ayuda"
      Top             =   90
      Width           =   400
   End
   Begin VB.Frame Frame1 
      Height          =   495
      Left            =   0
      TabIndex        =   100
      Top             =   0
      Width           =   1740
      Begin VB.CheckBox ChkZoom 
         Caption         =   "Zoom Automático"
         Height          =   225
         Left            =   120
         TabIndex        =   101
         Top             =   180
         Value           =   1  'Checked
         Width           =   1605
      End
   End
   Begin VB.CommandButton CmdVols 
      Caption         =   "Volumenes"
      Height          =   405
      Left            =   2220
      TabIndex        =   85
      Top             =   30
      Visible         =   0   'False
      Width           =   945
   End
   Begin VB.CommandButton CmdMas 
      Height          =   400
      Left            =   450
      Style           =   1  'Graphical
      TabIndex        =   83
      ToolTipText     =   "Rechazar Fichero"
      Top             =   0
      Visible         =   0   'False
      Width           =   400
   End
   Begin VB.CommandButton CmdExcel 
      Caption         =   "Excel"
      Height          =   400
      Left            =   60
      Style           =   1  'Graphical
      TabIndex        =   60
      ToolTipText     =   "Abrir Carpeta de Facturas"
      Top             =   60
      Visible         =   0   'False
      Width           =   1005
   End
   Begin VB.CommandButton CmdAyuda 
      Height          =   400
      Index           =   0
      Left            =   900
      Style           =   1  'Graphical
      TabIndex        =   59
      ToolTipText     =   "Ayuda"
      Top             =   120
      Visible         =   0   'False
      Width           =   400
   End
   Begin VB.CommandButton CmdSalir 
      Height          =   400
      Left            =   4905
      Style           =   1  'Graphical
      TabIndex        =   58
      ToolTipText     =   "Salir de la aplicación"
      Top             =   90
      Width           =   400
   End
   Begin VB.CommandButton CmdOrigen 
      Height          =   400
      Left            =   3420
      Style           =   1  'Graphical
      TabIndex        =   57
      ToolTipText     =   "Abrir Carpeta de Facturas"
      Top             =   90
      Width           =   400
   End
   Begin VB.CommandButton CmdExportar 
      Height          =   400
      Left            =   3015
      Style           =   1  'Graphical
      TabIndex        =   56
      ToolTipText     =   "Exportar"
      Top             =   90
      Width           =   400
   End
   Begin MSComctlLib.ImageList Img16 
      Left            =   3120
      Top             =   0
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   13
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Form1.frx":248C
            Key             =   "Aceptar"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Form1.frx":25E6
            Key             =   "llave"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Form1.frx":8E48
            Key             =   "Prohibido"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Form1.frx":93E2
            Key             =   "Apartar"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Form1.frx":953C
            Key             =   "Ayuda"
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Form1.frx":9696
            Key             =   "Salir"
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Form1.frx":97F0
            Key             =   "Carpeta"
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Form1.frx":994A
            Key             =   "Exportar"
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Form1.frx":9EE4
            Key             =   "Maestro"
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Form1.frx":A03E
            Key             =   "Modificar"
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Form1.frx":A198
            Key             =   "Cancelar"
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Form1.frx":A732
            Key             =   "Baja"
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Form1.frx":A88C
            Key             =   "Alta"
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.ImageList Img32 
      Left            =   3720
      Top             =   30
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   1
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Form1.frx":A9E6
            Key             =   "Salir"
         EndProperty
      EndProperty
   End
   Begin TabDlg.SSTab TabFacturas 
      Height          =   10230
      Left            =   0
      TabIndex        =   61
      Top             =   480
      Width           =   4695
      _ExtentX        =   8281
      _ExtentY        =   18045
      _Version        =   393216
      Style           =   1
      Tab             =   1
      TabHeight       =   520
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   " Fac Mantenimiento "
      TabPicture(0)   =   "Form1.frx":AD00
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "FraCabMantenimiento"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "CmdManApartar"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "CmdManAceptar"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "CmdManAlta"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "FraDetMantenimiento"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "CmdManBaja"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "CmdManModificar"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "CmdManCancelar"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "CmdDetAlta"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "CmdDetAceptar"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).Control(10)=   "CmdDetBaja"
      Tab(0).Control(10).Enabled=   0   'False
      Tab(0).Control(11)=   "CmdDetModificacion"
      Tab(0).Control(11).Enabled=   0   'False
      Tab(0).Control(12)=   "CmdDetCancelar"
      Tab(0).Control(12).Enabled=   0   'False
      Tab(0).Control(13)=   "CmdCalc(1)"
      Tab(0).Control(13).Enabled=   0   'False
      Tab(0).ControlCount=   14
      TabCaption(1)   =   "   Fac Siniestro   "
      TabPicture(1)   =   "Form1.frx":AD1C
      Tab(1).ControlEnabled=   -1  'True
      Tab(1).Control(0)=   "LblSumaBase"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).Control(1)=   "Label51"
      Tab(1).Control(1).Enabled=   0   'False
      Tab(1).Control(2)=   "FraDetSin"
      Tab(1).Control(2).Enabled=   0   'False
      Tab(1).Control(3)=   "CmdSinAlta"
      Tab(1).Control(3).Enabled=   0   'False
      Tab(1).Control(4)=   "FraCabSin"
      Tab(1).Control(4).Enabled=   0   'False
      Tab(1).Control(5)=   "CmdSinBaja"
      Tab(1).Control(5).Enabled=   0   'False
      Tab(1).Control(6)=   "CmdSinModificar"
      Tab(1).Control(6).Enabled=   0   'False
      Tab(1).Control(7)=   "CmdSinApartar"
      Tab(1).Control(7).Enabled=   0   'False
      Tab(1).Control(8)=   "CmdDetSinAceptar"
      Tab(1).Control(8).Enabled=   0   'False
      Tab(1).Control(9)=   "CmdDetSinAlta"
      Tab(1).Control(9).Enabled=   0   'False
      Tab(1).Control(10)=   "CmdDetSinBaja"
      Tab(1).Control(10).Enabled=   0   'False
      Tab(1).Control(11)=   "CmdDetSinModificar"
      Tab(1).Control(11).Enabled=   0   'False
      Tab(1).Control(12)=   "CmdDetSinCancelar"
      Tab(1).Control(12).Enabled=   0   'False
      Tab(1).Control(13)=   "CmdSinAceptar"
      Tab(1).Control(13).Enabled=   0   'False
      Tab(1).Control(14)=   "CmdSinCancelar"
      Tab(1).Control(14).Enabled=   0   'False
      Tab(1).Control(15)=   "AdoFicheros"
      Tab(1).Control(15).Enabled=   0   'False
      Tab(1).Control(16)=   "CmdCalc(0)"
      Tab(1).Control(16).Enabled=   0   'False
      Tab(1).Control(17)=   "GrdSiniestro"
      Tab(1).Control(17).Enabled=   0   'False
      Tab(1).ControlCount=   18
      TabCaption(2)   =   " Consultas "
      TabPicture(2)   =   "Form1.frx":AD38
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "GrdConsultas"
      Tab(2).Control(1)=   "Frame2"
      Tab(2).Control(2)=   "AdoConsultas"
      Tab(2).Control(3)=   "Label40"
      Tab(2).Control(4)=   "LblTotalRegistrosConsulta"
      Tab(2).ControlCount=   5
      Begin TrueOleDBGrid80.TDBGrid GrdSiniestro 
         Bindings        =   "Form1.frx":AD54
         Height          =   2175
         Left            =   150
         TabIndex        =   133
         Top             =   7875
         Width           =   4425
         _ExtentX        =   7805
         _ExtentY        =   3836
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Aut"
         Columns(0).DataField=   "NUM_AUTORIZACION"
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "M.O."
         Columns(1).DataField=   "MANO_OBRA"
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Dto M.O."
         Columns(2).DataField=   "DTO_MANO_OBRA"
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "Piezas"
         Columns(3).DataField=   "PIEZAS"
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).Caption=   "Dto Piezas"
         Columns(4).DataField=   "DTO_PIEZAS"
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   0
         Columns(5)._MaxComboItems=   5
         Columns(5).Caption=   "NºPzas"
         Columns(5).DataField=   "NUM_PIEZAS"
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(6)._VlistStyle=   0
         Columns(6)._MaxComboItems=   5
         Columns(6).Caption=   "Nº Horas"
         Columns(6).DataField=   "HORAS"
         Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(7)._VlistStyle=   0
         Columns(7)._MaxComboItems=   5
         Columns(7).Caption=   "Dto"
         Columns(7).DataField=   "DTO"
         Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(8)._VlistStyle=   0
         Columns(8)._MaxComboItems=   5
         Columns(8).Caption=   "Base"
         Columns(8).DataField=   "BASE"
         Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(9)._VlistStyle=   0
         Columns(9)._MaxComboItems=   5
         Columns(9).Caption=   "Reparación"
         Columns(9).DataField=   "REPARACION"
         Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   10
         Splits(0)._UserFlags=   0
         Splits(0).RecordSelectorWidth=   503
         Splits(0)._SavedRecordSelectors=   -1  'True
         Splits(0)._GSX_SAVERECORDSELECTORS=   0
         Splits(0).DividerColor=   13160660
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=10"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
         Splits(0)._ColumnProps(4)=   "Column(0).Visible=0"
         Splits(0)._ColumnProps(5)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(6)=   "Column(1).Width=2725"
         Splits(0)._ColumnProps(7)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(8)=   "Column(1)._WidthInPix=2646"
         Splits(0)._ColumnProps(9)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(10)=   "Column(2).Width=2725"
         Splits(0)._ColumnProps(11)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(12)=   "Column(2)._WidthInPix=2646"
         Splits(0)._ColumnProps(13)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(14)=   "Column(3).Width=2725"
         Splits(0)._ColumnProps(15)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(16)=   "Column(3)._WidthInPix=2646"
         Splits(0)._ColumnProps(17)=   "Column(3).Order=5"
         Splits(0)._ColumnProps(18)=   "Column(4).Width=2725"
         Splits(0)._ColumnProps(19)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(20)=   "Column(4)._WidthInPix=2646"
         Splits(0)._ColumnProps(21)=   "Column(4).Order=6"
         Splits(0)._ColumnProps(22)=   "Column(5).Width=2725"
         Splits(0)._ColumnProps(23)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(24)=   "Column(5)._WidthInPix=2646"
         Splits(0)._ColumnProps(25)=   "Column(5).Order=7"
         Splits(0)._ColumnProps(26)=   "Column(6).Width=2725"
         Splits(0)._ColumnProps(27)=   "Column(6).DividerColor=0"
         Splits(0)._ColumnProps(28)=   "Column(6)._WidthInPix=2646"
         Splits(0)._ColumnProps(29)=   "Column(6).Order=4"
         Splits(0)._ColumnProps(30)=   "Column(7).Width=2725"
         Splits(0)._ColumnProps(31)=   "Column(7).DividerColor=0"
         Splits(0)._ColumnProps(32)=   "Column(7)._WidthInPix=2646"
         Splits(0)._ColumnProps(33)=   "Column(7).Order=8"
         Splits(0)._ColumnProps(34)=   "Column(8).Width=2725"
         Splits(0)._ColumnProps(35)=   "Column(8).DividerColor=0"
         Splits(0)._ColumnProps(36)=   "Column(8)._WidthInPix=2646"
         Splits(0)._ColumnProps(37)=   "Column(8).Order=10"
         Splits(0)._ColumnProps(38)=   "Column(9).Width=2725"
         Splits(0)._ColumnProps(39)=   "Column(9).DividerColor=0"
         Splits(0)._ColumnProps(40)=   "Column(9)._WidthInPix=2646"
         Splits(0)._ColumnProps(41)=   "Column(9).Order=9"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   0
         PrintInfos(0).Name=   "piInternal 0"
         PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=Tahoma"
         PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=Tahoma"
         PrintInfos(0).PageHeaderHeight=   0
         PrintInfos(0).PageFooterHeight=   0
         PrintInfos.Count=   1
         AllowUpdate     =   0   'False
         DefColWidth     =   0
         HeadLines       =   1
         FootLines       =   1
         MultipleLines   =   0
         CellTipsWidth   =   0
         DeadAreaBackColor=   13160660
         RowDividerColor =   13160660
         RowSubDividerColor=   13160660
         DirectionAfterEnter=   1
         DirectionAfterTab=   1
         MaxRows         =   250000
         ViewColumnCaptionWidth=   0
         ViewColumnWidth =   0
         _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
         _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=3,.valignment=0,.bgcolor=&H80000005&"
         _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
         _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
         _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=0,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(5)   =   ":id=0,.fontname=Tahoma"
         _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bgcolor=&H80000018&,.bold=0,.fontsize=825"
         _StyleDefs(7)   =   ":id=1,.italic=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(8)   =   ":id=1,.fontname=Tahoma"
         _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
         _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=34"
         _StyleDefs(11)  =   "FooterStyle:id=3,.parent=1,.namedParent=35"
         _StyleDefs(12)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(13)  =   "SelectedStyle:id=6,.parent=1,.namedParent=36"
         _StyleDefs(14)  =   "EditorStyle:id=7,.parent=1"
         _StyleDefs(15)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=38"
         _StyleDefs(16)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=39"
         _StyleDefs(17)  =   "OddRowStyle:id=10,.parent=1,.namedParent=40"
         _StyleDefs(18)  =   "RecordSelectorStyle:id=11,.parent=2,.namedParent=41"
         _StyleDefs(19)  =   "FilterBarStyle:id=12,.parent=1,.namedParent=42"
         _StyleDefs(20)  =   "Splits(0).Style:id=13,.parent=1"
         _StyleDefs(21)  =   "Splits(0).CaptionStyle:id=22,.parent=4"
         _StyleDefs(22)  =   "Splits(0).HeadingStyle:id=14,.parent=2"
         _StyleDefs(23)  =   "Splits(0).FooterStyle:id=15,.parent=3"
         _StyleDefs(24)  =   "Splits(0).InactiveStyle:id=16,.parent=5"
         _StyleDefs(25)  =   "Splits(0).SelectedStyle:id=18,.parent=6"
         _StyleDefs(26)  =   "Splits(0).EditorStyle:id=17,.parent=7"
         _StyleDefs(27)  =   "Splits(0).HighlightRowStyle:id=19,.parent=8"
         _StyleDefs(28)  =   "Splits(0).EvenRowStyle:id=20,.parent=9"
         _StyleDefs(29)  =   "Splits(0).OddRowStyle:id=21,.parent=10"
         _StyleDefs(30)  =   "Splits(0).RecordSelectorStyle:id=23,.parent=11"
         _StyleDefs(31)  =   "Splits(0).FilterBarStyle:id=24,.parent=12"
         _StyleDefs(32)  =   "Splits(0).Columns(0).Style:id=28,.parent=13"
         _StyleDefs(33)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=14"
         _StyleDefs(34)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=15"
         _StyleDefs(35)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=17"
         _StyleDefs(36)  =   "Splits(0).Columns(1).Style:id=32,.parent=13,.bgcolor=&HBFECFF&"
         _StyleDefs(37)  =   "Splits(0).Columns(1).HeadingStyle:id=29,.parent=14"
         _StyleDefs(38)  =   "Splits(0).Columns(1).FooterStyle:id=30,.parent=15"
         _StyleDefs(39)  =   "Splits(0).Columns(1).EditorStyle:id=31,.parent=17"
         _StyleDefs(40)  =   "Splits(0).Columns(2).Style:id=46,.parent=13,.bgcolor=&HBFECFF&"
         _StyleDefs(41)  =   "Splits(0).Columns(2).HeadingStyle:id=43,.parent=14"
         _StyleDefs(42)  =   "Splits(0).Columns(2).FooterStyle:id=44,.parent=15"
         _StyleDefs(43)  =   "Splits(0).Columns(2).EditorStyle:id=45,.parent=17"
         _StyleDefs(44)  =   "Splits(0).Columns(3).Style:id=50,.parent=13,.bgcolor=&HFFF1D9&"
         _StyleDefs(45)  =   "Splits(0).Columns(3).HeadingStyle:id=47,.parent=14"
         _StyleDefs(46)  =   "Splits(0).Columns(3).FooterStyle:id=48,.parent=15"
         _StyleDefs(47)  =   "Splits(0).Columns(3).EditorStyle:id=49,.parent=17"
         _StyleDefs(48)  =   "Splits(0).Columns(4).Style:id=54,.parent=13,.bgcolor=&HFFF1D9&"
         _StyleDefs(49)  =   "Splits(0).Columns(4).HeadingStyle:id=51,.parent=14"
         _StyleDefs(50)  =   "Splits(0).Columns(4).FooterStyle:id=52,.parent=15"
         _StyleDefs(51)  =   "Splits(0).Columns(4).EditorStyle:id=53,.parent=17"
         _StyleDefs(52)  =   "Splits(0).Columns(5).Style:id=58,.parent=13,.bgcolor=&HFFF1D9&"
         _StyleDefs(53)  =   "Splits(0).Columns(5).HeadingStyle:id=55,.parent=14"
         _StyleDefs(54)  =   "Splits(0).Columns(5).FooterStyle:id=56,.parent=15"
         _StyleDefs(55)  =   "Splits(0).Columns(5).EditorStyle:id=57,.parent=17"
         _StyleDefs(56)  =   "Splits(0).Columns(6).Style:id=62,.parent=13,.bgcolor=&HBFECFF&"
         _StyleDefs(57)  =   "Splits(0).Columns(6).HeadingStyle:id=59,.parent=14"
         _StyleDefs(58)  =   "Splits(0).Columns(6).FooterStyle:id=60,.parent=15"
         _StyleDefs(59)  =   "Splits(0).Columns(6).EditorStyle:id=61,.parent=17"
         _StyleDefs(60)  =   "Splits(0).Columns(7).Style:id=66,.parent=13"
         _StyleDefs(61)  =   "Splits(0).Columns(7).HeadingStyle:id=63,.parent=14"
         _StyleDefs(62)  =   "Splits(0).Columns(7).FooterStyle:id=64,.parent=15"
         _StyleDefs(63)  =   "Splits(0).Columns(7).EditorStyle:id=65,.parent=17"
         _StyleDefs(64)  =   "Splits(0).Columns(8).Style:id=70,.parent=13"
         _StyleDefs(65)  =   "Splits(0).Columns(8).HeadingStyle:id=67,.parent=14"
         _StyleDefs(66)  =   "Splits(0).Columns(8).FooterStyle:id=68,.parent=15"
         _StyleDefs(67)  =   "Splits(0).Columns(8).EditorStyle:id=69,.parent=17"
         _StyleDefs(68)  =   "Splits(0).Columns(9).Style:id=74,.parent=13"
         _StyleDefs(69)  =   "Splits(0).Columns(9).HeadingStyle:id=71,.parent=14"
         _StyleDefs(70)  =   "Splits(0).Columns(9).FooterStyle:id=72,.parent=15"
         _StyleDefs(71)  =   "Splits(0).Columns(9).EditorStyle:id=73,.parent=17"
         _StyleDefs(72)  =   "Named:id=33:Normal"
         _StyleDefs(73)  =   ":id=33,.parent=0"
         _StyleDefs(74)  =   "Named:id=34:Heading"
         _StyleDefs(75)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(76)  =   ":id=34,.wraptext=-1"
         _StyleDefs(77)  =   "Named:id=35:Footing"
         _StyleDefs(78)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(79)  =   "Named:id=36:Selected"
         _StyleDefs(80)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(81)  =   "Named:id=37:Caption"
         _StyleDefs(82)  =   ":id=37,.parent=34,.alignment=2"
         _StyleDefs(83)  =   "Named:id=38:HighlightRow"
         _StyleDefs(84)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(85)  =   "Named:id=39:EvenRow"
         _StyleDefs(86)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
         _StyleDefs(87)  =   "Named:id=40:OddRow"
         _StyleDefs(88)  =   ":id=40,.parent=33"
         _StyleDefs(89)  =   "Named:id=41:RecordSelector"
         _StyleDefs(90)  =   ":id=41,.parent=34"
         _StyleDefs(91)  =   "Named:id=42:FilterBar"
         _StyleDefs(92)  =   ":id=42,.parent=33"
      End
      Begin TrueOleDBGrid80.TDBGrid GrdConsultas 
         Bindings        =   "Form1.frx":AD70
         Height          =   5505
         Left            =   -74970
         TabIndex        =   86
         Top             =   4125
         Width           =   4605
         _ExtentX        =   8123
         _ExtentY        =   9710
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "NIF"
         Columns(0).DataField=   "NIF"
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Nº FACTURA"
         Columns(1).DataField=   "NUM_FACTURA"
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "FECHA"
         Columns(2).DataField=   "FECHA"
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "Nº AUT."
         Columns(3).DataField=   "NUM_AUTORIZACION"
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).Caption=   "TOTAL"
         Columns(4).DataField=   "TOTAL"
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   0
         Columns(5)._MaxComboItems=   5
         Columns(5).Caption=   "CLAVE"
         Columns(5).DataField=   "CLAVE"
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(6)._VlistStyle=   0
         Columns(6)._MaxComboItems=   5
         Columns(6).Caption=   "FECHA RECEPCION"
         Columns(6).DataField=   "FECHARECEPCION"
         Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(7)._VlistStyle=   0
         Columns(7)._MaxComboItems=   5
         Columns(7).Caption=   "MATRICULA"
         Columns(7).DataField=   "MATRICULA"
         Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(8)._VlistStyle=   0
         Columns(8)._MaxComboItems=   5
         Columns(8).Caption=   "Cr.Caja"
         Columns(8).DataField=   "CRITERIOCAJA"
         Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   9
         Splits(0)._UserFlags=   0
         Splits(0).RecordSelectorWidth=   503
         Splits(0)._SavedRecordSelectors=   -1  'True
         Splits(0)._GSX_SAVERECORDSELECTORS=   0
         Splits(0).DividerColor=   13160660
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=9"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=2752"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
         Splits(0)._ColumnProps(4)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(5)=   "Column(1).Width=2752"
         Splits(0)._ColumnProps(6)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(7)=   "Column(1)._WidthInPix=2646"
         Splits(0)._ColumnProps(8)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(9)=   "Column(2).Width=2752"
         Splits(0)._ColumnProps(10)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(11)=   "Column(2)._WidthInPix=2646"
         Splits(0)._ColumnProps(12)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(13)=   "Column(3).Width=2752"
         Splits(0)._ColumnProps(14)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(15)=   "Column(3)._WidthInPix=2646"
         Splits(0)._ColumnProps(16)=   "Column(3).Order=4"
         Splits(0)._ColumnProps(17)=   "Column(4).Width=2752"
         Splits(0)._ColumnProps(18)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(19)=   "Column(4)._WidthInPix=2646"
         Splits(0)._ColumnProps(20)=   "Column(4).Order=5"
         Splits(0)._ColumnProps(21)=   "Column(5).Width=2752"
         Splits(0)._ColumnProps(22)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(23)=   "Column(5)._WidthInPix=2646"
         Splits(0)._ColumnProps(24)=   "Column(5).Order=6"
         Splits(0)._ColumnProps(25)=   "Column(6).Width=2752"
         Splits(0)._ColumnProps(26)=   "Column(6).DividerColor=0"
         Splits(0)._ColumnProps(27)=   "Column(6)._WidthInPix=2646"
         Splits(0)._ColumnProps(28)=   "Column(6).Order=7"
         Splits(0)._ColumnProps(29)=   "Column(7).Width=2752"
         Splits(0)._ColumnProps(30)=   "Column(7).DividerColor=0"
         Splits(0)._ColumnProps(31)=   "Column(7)._WidthInPix=2646"
         Splits(0)._ColumnProps(32)=   "Column(7).Order=8"
         Splits(0)._ColumnProps(33)=   "Column(8).Width=3810"
         Splits(0)._ColumnProps(34)=   "Column(8).DividerColor=0"
         Splits(0)._ColumnProps(35)=   "Column(8)._WidthInPix=3704"
         Splits(0)._ColumnProps(36)=   "Column(8).Order=9"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   0
         PrintInfos(0).Name=   "piInternal 0"
         PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=Courier New"
         PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=Courier New"
         PrintInfos(0).PageHeaderHeight=   0
         PrintInfos(0).PageFooterHeight=   0
         PrintInfos.Count=   1
         AllowUpdate     =   0   'False
         DefColWidth     =   0
         HeadLines       =   1
         FootLines       =   1
         MultipleLines   =   0
         CellTipsWidth   =   0
         DeadAreaBackColor=   13160660
         RowDividerColor =   13160660
         RowSubDividerColor=   13160660
         DirectionAfterEnter=   1
         DirectionAfterTab=   1
         MaxRows         =   250000
         ViewColumnCaptionWidth=   0
         ViewColumnWidth =   0
         _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
         _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=3,.valignment=0,.bgcolor=&H80000005&"
         _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
         _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
         _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=44,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(5)   =   ":id=0,.fontname=Tahoma"
         _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bgcolor=&H80000018&,.bold=0,.fontsize=825"
         _StyleDefs(7)   =   ":id=1,.italic=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(8)   =   ":id=1,.fontname=Courier New"
         _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
         _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=34"
         _StyleDefs(11)  =   "FooterStyle:id=3,.parent=1,.namedParent=35"
         _StyleDefs(12)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(13)  =   "SelectedStyle:id=6,.parent=1,.namedParent=36"
         _StyleDefs(14)  =   "EditorStyle:id=7,.parent=1"
         _StyleDefs(15)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=38"
         _StyleDefs(16)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=39"
         _StyleDefs(17)  =   "OddRowStyle:id=10,.parent=1,.namedParent=40"
         _StyleDefs(18)  =   "RecordSelectorStyle:id=11,.parent=2,.namedParent=41"
         _StyleDefs(19)  =   "FilterBarStyle:id=12,.parent=1,.namedParent=42"
         _StyleDefs(20)  =   "Splits(0).Style:id=13,.parent=1"
         _StyleDefs(21)  =   "Splits(0).CaptionStyle:id=22,.parent=4"
         _StyleDefs(22)  =   "Splits(0).HeadingStyle:id=14,.parent=2"
         _StyleDefs(23)  =   "Splits(0).FooterStyle:id=15,.parent=3"
         _StyleDefs(24)  =   "Splits(0).InactiveStyle:id=16,.parent=5"
         _StyleDefs(25)  =   "Splits(0).SelectedStyle:id=18,.parent=6"
         _StyleDefs(26)  =   "Splits(0).EditorStyle:id=17,.parent=7"
         _StyleDefs(27)  =   "Splits(0).HighlightRowStyle:id=19,.parent=8"
         _StyleDefs(28)  =   "Splits(0).EvenRowStyle:id=20,.parent=9"
         _StyleDefs(29)  =   "Splits(0).OddRowStyle:id=21,.parent=10"
         _StyleDefs(30)  =   "Splits(0).RecordSelectorStyle:id=23,.parent=11"
         _StyleDefs(31)  =   "Splits(0).FilterBarStyle:id=24,.parent=12"
         _StyleDefs(32)  =   "Splits(0).Columns(0).Style:id=28,.parent=13"
         _StyleDefs(33)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=14"
         _StyleDefs(34)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=15"
         _StyleDefs(35)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=17"
         _StyleDefs(36)  =   "Splits(0).Columns(1).Style:id=32,.parent=13"
         _StyleDefs(37)  =   "Splits(0).Columns(1).HeadingStyle:id=29,.parent=14"
         _StyleDefs(38)  =   "Splits(0).Columns(1).FooterStyle:id=30,.parent=15"
         _StyleDefs(39)  =   "Splits(0).Columns(1).EditorStyle:id=31,.parent=17"
         _StyleDefs(40)  =   "Splits(0).Columns(2).Style:id=46,.parent=13"
         _StyleDefs(41)  =   "Splits(0).Columns(2).HeadingStyle:id=43,.parent=14"
         _StyleDefs(42)  =   "Splits(0).Columns(2).FooterStyle:id=44,.parent=15"
         _StyleDefs(43)  =   "Splits(0).Columns(2).EditorStyle:id=45,.parent=17"
         _StyleDefs(44)  =   "Splits(0).Columns(3).Style:id=59,.parent=13"
         _StyleDefs(45)  =   "Splits(0).Columns(3).HeadingStyle:id=56,.parent=14"
         _StyleDefs(46)  =   "Splits(0).Columns(3).FooterStyle:id=57,.parent=15"
         _StyleDefs(47)  =   "Splits(0).Columns(3).EditorStyle:id=58,.parent=17"
         _StyleDefs(48)  =   "Splits(0).Columns(4).Style:id=50,.parent=13"
         _StyleDefs(49)  =   "Splits(0).Columns(4).HeadingStyle:id=47,.parent=14"
         _StyleDefs(50)  =   "Splits(0).Columns(4).FooterStyle:id=48,.parent=15"
         _StyleDefs(51)  =   "Splits(0).Columns(4).EditorStyle:id=49,.parent=17"
         _StyleDefs(52)  =   "Splits(0).Columns(5).Style:id=55,.parent=13"
         _StyleDefs(53)  =   "Splits(0).Columns(5).HeadingStyle:id=52,.parent=14"
         _StyleDefs(54)  =   "Splits(0).Columns(5).FooterStyle:id=53,.parent=15"
         _StyleDefs(55)  =   "Splits(0).Columns(5).EditorStyle:id=54,.parent=17"
         _StyleDefs(56)  =   "Splits(0).Columns(6).Style:id=63,.parent=13"
         _StyleDefs(57)  =   "Splits(0).Columns(6).HeadingStyle:id=60,.parent=14"
         _StyleDefs(58)  =   "Splits(0).Columns(6).FooterStyle:id=61,.parent=15"
         _StyleDefs(59)  =   "Splits(0).Columns(6).EditorStyle:id=62,.parent=17"
         _StyleDefs(60)  =   "Splits(0).Columns(7).Style:id=67,.parent=13"
         _StyleDefs(61)  =   "Splits(0).Columns(7).HeadingStyle:id=64,.parent=14"
         _StyleDefs(62)  =   "Splits(0).Columns(7).FooterStyle:id=65,.parent=15"
         _StyleDefs(63)  =   "Splits(0).Columns(7).EditorStyle:id=66,.parent=17"
         _StyleDefs(64)  =   "Splits(0).Columns(8).Style:id=71,.parent=13"
         _StyleDefs(65)  =   "Splits(0).Columns(8).HeadingStyle:id=68,.parent=14"
         _StyleDefs(66)  =   "Splits(0).Columns(8).FooterStyle:id=69,.parent=15"
         _StyleDefs(67)  =   "Splits(0).Columns(8).EditorStyle:id=70,.parent=17"
         _StyleDefs(68)  =   "Named:id=33:Normal"
         _StyleDefs(69)  =   ":id=33,.parent=0"
         _StyleDefs(70)  =   "Named:id=34:Heading"
         _StyleDefs(71)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(72)  =   ":id=34,.wraptext=-1"
         _StyleDefs(73)  =   "Named:id=35:Footing"
         _StyleDefs(74)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(75)  =   "Named:id=36:Selected"
         _StyleDefs(76)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(77)  =   "Named:id=37:Caption"
         _StyleDefs(78)  =   ":id=37,.parent=34,.alignment=2"
         _StyleDefs(79)  =   "Named:id=38:HighlightRow"
         _StyleDefs(80)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(81)  =   "Named:id=39:EvenRow"
         _StyleDefs(82)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
         _StyleDefs(83)  =   "Named:id=40:OddRow"
         _StyleDefs(84)  =   ":id=40,.parent=33"
         _StyleDefs(85)  =   "Named:id=41:RecordSelector"
         _StyleDefs(86)  =   ":id=41,.parent=34"
         _StyleDefs(87)  =   "Named:id=42:FilterBar"
         _StyleDefs(88)  =   ":id=42,.parent=33"
         _StyleDefs(89)  =   "Named:id=51:Rojo"
         _StyleDefs(90)  =   ":id=51,.parent=39,.bgcolor=&HB3A6F0&"
      End
      Begin VB.CommandButton CmdCalc 
         Height          =   400
         Index           =   1
         Left            =   -74880
         Picture         =   "Form1.frx":AD8B
         Style           =   1  'Graphical
         TabIndex        =   158
         ToolTipText     =   "Separar Factura por falta de datos o datos incorrectos"
         Top             =   240
         Width           =   400
      End
      Begin VB.CommandButton CmdCalc 
         Height          =   400
         Index           =   0
         Left            =   90
         Picture         =   "Form1.frx":B095
         Style           =   1  'Graphical
         TabIndex        =   156
         ToolTipText     =   "Separar Factura por falta de datos o datos incorrectos"
         Top             =   390
         Width           =   400
      End
      Begin MSAdodcLib.Adodc AdoFicheros 
         Height          =   330
         Left            =   120
         Top             =   420
         Visible         =   0   'False
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   582
         ConnectMode     =   0
         CursorLocation  =   3
         IsolationLevel  =   -1
         ConnectionTimeout=   15
         CommandTimeout  =   30
         CursorType      =   3
         LockType        =   3
         CommandType     =   8
         CursorOptions   =   0
         CacheSize       =   50
         MaxRecords      =   0
         BOFAction       =   0
         EOFAction       =   0
         ConnectStringType=   1
         Appearance      =   1
         BackColor       =   -2147483643
         ForeColor       =   -2147483640
         Orientation     =   0
         Enabled         =   -1
         Connect         =   ""
         OLEDBString     =   ""
         OLEDBFile       =   ""
         DataSourceName  =   ""
         OtherAttributes =   ""
         UserName        =   ""
         Password        =   ""
         RecordSource    =   ""
         Caption         =   "AdoFicheros"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _Version        =   393216
      End
      Begin VB.CommandButton CmdSinCancelar 
         Enabled         =   0   'False
         Height          =   400
         Left            =   3345
         Style           =   1  'Graphical
         TabIndex        =   36
         ToolTipText     =   "Cancelar"
         Top             =   390
         Width           =   400
      End
      Begin VB.CommandButton CmdSinAceptar 
         Enabled         =   0   'False
         Height          =   400
         Left            =   2955
         Style           =   1  'Graphical
         TabIndex        =   35
         ToolTipText     =   "Aceptar"
         Top             =   390
         Width           =   400
      End
      Begin VB.CommandButton CmdDetSinCancelar 
         Enabled         =   0   'False
         Height          =   315
         Left            =   4200
         Style           =   1  'Graphical
         TabIndex        =   39
         ToolTipText     =   "Cancelar"
         Top             =   4785
         Width           =   315
      End
      Begin VB.CommandButton CmdDetSinModificar 
         Enabled         =   0   'False
         Height          =   315
         Left            =   3510
         Style           =   1  'Graphical
         TabIndex        =   38
         ToolTipText     =   "Modificacion de Detalle"
         Top             =   4785
         Width           =   315
      End
      Begin VB.CommandButton CmdDetSinBaja 
         Enabled         =   0   'False
         Height          =   315
         Left            =   3210
         Style           =   1  'Graphical
         TabIndex        =   37
         ToolTipText     =   "Baja de Detalle"
         Top             =   4785
         Width           =   315
      End
      Begin VB.CommandButton CmdDetSinAlta 
         Enabled         =   0   'False
         Height          =   315
         Left            =   2910
         Style           =   1  'Graphical
         TabIndex        =   34
         ToolTipText     =   "Alta de Detalle"
         Top             =   4785
         Width           =   315
      End
      Begin VB.CommandButton CmdDetSinAceptar 
         Enabled         =   0   'False
         Height          =   315
         Left            =   3900
         Style           =   1  'Graphical
         TabIndex        =   118
         ToolTipText     =   "Aceptar"
         Top             =   4785
         Width           =   315
      End
      Begin VB.CommandButton CmdDetCancelar 
         Height          =   315
         Left            =   -70770
         Style           =   1  'Graphical
         TabIndex        =   17
         ToolTipText     =   "Cancelar"
         Top             =   4755
         Width           =   315
      End
      Begin VB.CommandButton CmdDetModificacion 
         Height          =   315
         Left            =   -71460
         Style           =   1  'Graphical
         TabIndex        =   15
         ToolTipText     =   "Modificacion de Detalle"
         Top             =   4755
         Width           =   315
      End
      Begin VB.CommandButton CmdDetBaja 
         Height          =   315
         Left            =   -71760
         Style           =   1  'Graphical
         TabIndex        =   14
         ToolTipText     =   "Baja de Detalle"
         Top             =   4755
         Width           =   315
      End
      Begin VB.CommandButton CmdDetAceptar 
         Height          =   315
         Left            =   -71070
         Style           =   1  'Graphical
         TabIndex        =   16
         ToolTipText     =   "Aceptar"
         Top             =   4755
         Width           =   315
      End
      Begin VB.CommandButton CmdDetAlta 
         Height          =   315
         Left            =   -72060
         Style           =   1  'Graphical
         TabIndex        =   11
         ToolTipText     =   "Alta de Detalle"
         Top             =   4755
         Width           =   315
      End
      Begin VB.CommandButton CmdSinApartar 
         Enabled         =   0   'False
         Height          =   400
         Left            =   4140
         Style           =   1  'Graphical
         TabIndex        =   49
         ToolTipText     =   "Separar Factura por falta de datos o datos incorrectos"
         Top             =   390
         Width           =   400
      End
      Begin VB.Frame Frame2 
         Caption         =   "Parámetros de Búsqueda"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3510
         Left            =   -74880
         TabIndex        =   87
         Top             =   600
         Width           =   4575
         Begin VB.TextBox txtCriterioCajaCon 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Height          =   285
            Left            =   1440
            TabIndex        =   203
            Top             =   2840
            Width           =   345
         End
         Begin VB.TextBox TxtConMatricula 
            BackColor       =   &H00C0FFFF&
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   1395
            TabIndex        =   179
            Top             =   1350
            Width           =   1845
         End
         Begin VB.TextBox TxtConClave 
            BackColor       =   &H00C0FFFF&
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   1395
            TabIndex        =   165
            Top             =   1710
            Width           =   1845
         End
         Begin VB.TextBox TxtConAuto 
            BackColor       =   &H00C0FFFF&
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   1395
            TabIndex        =   163
            Top             =   990
            Width           =   1845
         End
         Begin VB.CommandButton Command3 
            Caption         =   "Command3"
            Height          =   465
            Left            =   3735
            TabIndex        =   152
            Top             =   1395
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.CommandButton Command2 
            Caption         =   "Command2"
            Height          =   435
            Left            =   3780
            TabIndex        =   151
            Top             =   930
            Visible         =   0   'False
            Width           =   705
         End
         Begin VB.CommandButton CmdMaeEmpresas3 
            Height          =   315
            Left            =   3285
            Picture         =   "Form1.frx":B39F
            Style           =   1  'Graphical
            TabIndex        =   55
            ToolTipText     =   "Seleccionar Empresa y Nif/Cif"
            Top             =   240
            Width           =   315
         End
         Begin VB.CommandButton CmdVerConsulta 
            Caption         =   "Ver"
            Enabled         =   0   'False
            Height          =   555
            Left            =   3750
            Picture         =   "Form1.frx":B4E9
            Style           =   1  'Graphical
            TabIndex        =   45
            ToolTipText     =   "Ver la Factura seleccionada"
            Top             =   2205
            Width           =   735
         End
         Begin VB.OptionButton OptTipo 
            Caption         =   "Siniestros"
            Height          =   195
            Index           =   1
            Left            =   2250
            TabIndex        =   43
            Top             =   3135
            Value           =   -1  'True
            Width           =   1095
         End
         Begin VB.OptionButton OptTipo 
            Caption         =   "Mantenimientos"
            Height          =   195
            Index           =   0
            Left            =   720
            TabIndex        =   42
            Top             =   3135
            Width           =   1485
         End
         Begin VB.TextBox TxtConNum 
            BackColor       =   &H00C0FFFF&
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   1395
            TabIndex        =   41
            Top             =   630
            Width           =   1845
         End
         Begin VB.TextBox TxtConNif 
            BackColor       =   &H00C0FFFF&
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   1395
            TabIndex        =   40
            Top             =   240
            Width           =   1845
         End
         Begin VB.CommandButton CmdBuscar 
            Caption         =   "Buscar"
            Height          =   585
            Left            =   3780
            Picture         =   "Form1.frx":BDB3
            Style           =   1  'Graphical
            TabIndex        =   44
            ToolTipText     =   "Realizar búsqueda según parámetros"
            Top             =   180
            Width           =   700
         End
         Begin TDBDate6Ctl.TDBDate TxtConFecDes 
            Height          =   315
            Left            =   1440
            TabIndex        =   128
            Top             =   2115
            Width           =   1155
            _Version        =   65536
            _ExtentX        =   2037
            _ExtentY        =   556
            Calendar        =   "Form1.frx":C33D
            Caption         =   "Form1.frx":C440
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            DropDown        =   "Form1.frx":C4A5
            Keys            =   "Form1.frx":C4C3
            Spin            =   "Form1.frx":C521
            AlignHorizontal =   0
            AlignVertical   =   0
            Appearance      =   1
            BackColor       =   12648447
            BorderStyle     =   1
            BtnPositioning  =   0
            ClipMode        =   0
            CursorPosition  =   0
            DataProperty    =   0
            DisplayFormat   =   "dd/mm/yy"
            EditMode        =   0
            Enabled         =   -1
            ErrorBeep       =   0
            FirstMonth      =   4
            ForeColor       =   -2147483640
            Format          =   "dd/mm/yy"
            HighlightText   =   0
            IMEMode         =   3
            MarginBottom    =   1
            MarginLeft      =   1
            MarginRight     =   1
            MarginTop       =   1
            MaxDate         =   2958465
            MinDate         =   -657434
            MousePointer    =   0
            MoveOnLRKey     =   0
            OLEDragMode     =   0
            OLEDropMode     =   0
            PromptChar      =   "_"
            ReadOnly        =   0
            ShowContextMenu =   -1
            ShowLiterals    =   0
            TabAction       =   0
            Text            =   "__/__/__"
            ValidateMode    =   0
            ValueVT         =   2010185729
            Value           =   2.12482833205922E-314
            CenturyMode     =   0
         End
         Begin TDBDate6Ctl.TDBDate TxtConFecHas 
            Height          =   315
            Left            =   1440
            TabIndex        =   130
            Top             =   2475
            Width           =   1155
            _Version        =   65536
            _ExtentX        =   2037
            _ExtentY        =   556
            Calendar        =   "Form1.frx":C549
            Caption         =   "Form1.frx":C64C
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            DropDown        =   "Form1.frx":C6B1
            Keys            =   "Form1.frx":C6CF
            Spin            =   "Form1.frx":C72D
            AlignHorizontal =   0
            AlignVertical   =   0
            Appearance      =   1
            BackColor       =   12648447
            BorderStyle     =   1
            BtnPositioning  =   0
            ClipMode        =   0
            CursorPosition  =   0
            DataProperty    =   0
            DisplayFormat   =   "dd/mm/yy"
            EditMode        =   0
            Enabled         =   -1
            ErrorBeep       =   0
            FirstMonth      =   4
            ForeColor       =   -2147483640
            Format          =   "dd/mm/yy"
            HighlightText   =   0
            IMEMode         =   3
            MarginBottom    =   1
            MarginLeft      =   1
            MarginRight     =   1
            MarginTop       =   1
            MaxDate         =   2958465
            MinDate         =   -657434
            MousePointer    =   0
            MoveOnLRKey     =   0
            OLEDragMode     =   0
            OLEDropMode     =   0
            PromptChar      =   "_"
            ReadOnly        =   0
            ShowContextMenu =   -1
            ShowLiterals    =   0
            TabAction       =   0
            Text            =   "__/__/__"
            ValidateMode    =   0
            ValueVT         =   2010185729
            Value           =   2.12482833205922E-314
            CenturyMode     =   0
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            Caption         =   "Criterio de Caja"
            Height          =   255
            Index           =   4
            Left            =   120
            TabIndex        =   205
            Top             =   2885
            Width           =   1200
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            Caption         =   "Criterio de Caja"
            Height          =   15
            Index           =   3
            Left            =   120
            TabIndex        =   204
            Top             =   2940
            Width           =   1200
         End
         Begin VB.Label Label14 
            Alignment       =   1  'Right Justify
            Caption         =   "MATRICULA"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   3
            Left            =   45
            TabIndex        =   180
            Top             =   1440
            Width           =   1305
         End
         Begin VB.Label Label14 
            Alignment       =   1  'Right Justify
            Caption         =   "CLAVE"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   2
            Left            =   225
            TabIndex        =   166
            Top             =   1800
            Width           =   1125
         End
         Begin VB.Label Label14 
            Alignment       =   1  'Right Justify
            Caption         =   "AUTORIZACION"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   1
            Left            =   45
            TabIndex        =   164
            Top             =   1080
            Width           =   1305
         End
         Begin VB.Label Label36 
            Alignment       =   1  'Right Justify
            Caption         =   "Fecha Hasta"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   270
            TabIndex        =   131
            Top             =   2535
            Width           =   1125
         End
         Begin VB.Label Label35 
            Alignment       =   1  'Right Justify
            Caption         =   "Fecha Desde"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   270
            TabIndex        =   129
            Top             =   2175
            Width           =   1125
         End
         Begin VB.Label Label14 
            Alignment       =   1  'Right Justify
            Caption         =   "Nº FACTURA"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   0
            Left            =   225
            TabIndex        =   89
            Top             =   720
            Width           =   1125
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            Caption         =   "NIF"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   885
            TabIndex        =   88
            Top             =   330
            Width           =   435
         End
      End
      Begin MSAdodcLib.Adodc AdoConsultas 
         Height          =   330
         Left            =   -73830
         Top             =   5400
         Visible         =   0   'False
         Width           =   2265
         _ExtentX        =   3995
         _ExtentY        =   582
         ConnectMode     =   0
         CursorLocation  =   3
         IsolationLevel  =   -1
         ConnectionTimeout=   15
         CommandTimeout  =   30
         CursorType      =   3
         LockType        =   3
         CommandType     =   8
         CursorOptions   =   0
         CacheSize       =   50
         MaxRecords      =   0
         BOFAction       =   0
         EOFAction       =   0
         ConnectStringType=   1
         Appearance      =   1
         BackColor       =   -2147483643
         ForeColor       =   -2147483640
         Orientation     =   0
         Enabled         =   -1
         Connect         =   ""
         OLEDBString     =   ""
         OLEDBFile       =   ""
         DataSourceName  =   ""
         OtherAttributes =   ""
         UserName        =   ""
         Password        =   ""
         RecordSource    =   ""
         Caption         =   "Adodc1"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _Version        =   393216
      End
      Begin VB.CommandButton Command1 
         Caption         =   "Command1"
         Height          =   255
         Left            =   1590
         TabIndex        =   84
         Top             =   -480
         Width           =   285
      End
      Begin VB.CommandButton CmdSinModificar 
         Height          =   400
         Left            =   2505
         Style           =   1  'Graphical
         TabIndex        =   48
         ToolTipText     =   "Modificación de Factura"
         Top             =   390
         Width           =   400
      End
      Begin VB.CommandButton CmdSinBaja 
         Height          =   400
         Left            =   2115
         Style           =   1  'Graphical
         TabIndex        =   47
         ToolTipText     =   "Baja de Factura"
         Top             =   390
         Width           =   400
      End
      Begin VB.CommandButton CmdManCancelar 
         Height          =   400
         Left            =   -71340
         Style           =   1  'Graphical
         TabIndex        =   13
         ToolTipText     =   "Cancelar"
         Top             =   350
         Width           =   400
      End
      Begin VB.CommandButton CmdManModificar 
         Height          =   400
         Left            =   -72180
         Style           =   1  'Graphical
         TabIndex        =   63
         ToolTipText     =   "Modificación de Factura"
         Top             =   350
         Width           =   400
      End
      Begin VB.CommandButton CmdManBaja 
         Height          =   400
         Left            =   -72570
         Style           =   1  'Graphical
         TabIndex        =   64
         ToolTipText     =   "Baja de Factura"
         Top             =   350
         Width           =   400
      End
      Begin VB.Frame FraCabSin 
         Caption         =   "Cabecera de Factura"
         Height          =   3930
         Left            =   60
         TabIndex        =   72
         Top             =   810
         Width           =   4575
         Begin VB.TextBox txtCriterioCajaSin 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Height          =   285
            Left            =   1350
            TabIndex        =   30
            Top             =   2760
            Width           =   345
         End
         Begin VB.CheckBox ChkRecupera 
            Alignment       =   1  'Right Justify
            Caption         =   "Esta factura estaba Rechazada ¿La Recupera?"
            Enabled         =   0   'False
            Height          =   555
            Left            =   2640
            TabIndex        =   149
            Top             =   3000
            Visible         =   0   'False
            Width           =   1695
         End
         Begin VB.TextBox TxtSinIva 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Height          =   315
            Left            =   3360
            TabIndex        =   29
            Top             =   2325
            Width           =   945
         End
         Begin VB.TextBox TxtSinTot 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Height          =   315
            Left            =   3360
            TabIndex        =   31
            Top             =   2715
            Width           =   945
         End
         Begin VB.TextBox TxtSinDto 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Height          =   315
            Left            =   1350
            TabIndex        =   28
            Top             =   2355
            Width           =   945
         End
         Begin VB.TextBox TxtSinBase 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Height          =   315
            Left            =   1350
            TabIndex        =   26
            Top             =   1995
            Width           =   945
         End
         Begin VB.CommandButton CmdMaeEmpresas2 
            Enabled         =   0   'False
            Height          =   315
            Left            =   3360
            Picture         =   "Form1.frx":C755
            Style           =   1  'Graphical
            TabIndex        =   106
            ToolTipText     =   "Seleccionar Desglose"
            Top             =   210
            Width           =   315
         End
         Begin VB.TextBox TxtSinNif 
            BackColor       =   &H00C0FFC0&
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   1320
            Locked          =   -1  'True
            MaxLength       =   30
            ScrollBars      =   2  'Vertical
            TabIndex        =   105
            TabStop         =   0   'False
            Top             =   240
            Width           =   1965
         End
         Begin VB.TextBox TxtSinDes 
            Alignment       =   2  'Center
            BackColor       =   &H00C0FFFF&
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   90
            MaxLength       =   30
            ScrollBars      =   2  'Vertical
            TabIndex        =   33
            Top             =   3570
            Width           =   4365
         End
         Begin VB.ComboBox CmbSinIva 
            BackColor       =   &H00C0FFFF&
            Height          =   315
            ItemData        =   "Form1.frx":C89F
            Left            =   3360
            List            =   "Form1.frx":C8A1
            TabIndex        =   27
            Top             =   1935
            Width           =   705
         End
         Begin TDBDate6Ctl.TDBDate TxtSinFec 
            Height          =   315
            Left            =   1350
            TabIndex        =   22
            Top             =   600
            Width           =   1485
            _Version        =   65536
            _ExtentX        =   2619
            _ExtentY        =   556
            Calendar        =   "Form1.frx":C8A3
            Caption         =   "Form1.frx":C9A6
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            DropDown        =   "Form1.frx":CA0B
            Keys            =   "Form1.frx":CA29
            Spin            =   "Form1.frx":CA87
            AlignHorizontal =   0
            AlignVertical   =   0
            Appearance      =   1
            BackColor       =   12648447
            BorderStyle     =   1
            BtnPositioning  =   0
            ClipMode        =   0
            CursorPosition  =   0
            DataProperty    =   0
            DisplayFormat   =   "dd/mm/yy"
            EditMode        =   0
            Enabled         =   -1
            ErrorBeep       =   0
            FirstMonth      =   4
            ForeColor       =   -2147483640
            Format          =   "dd/mm/yy"
            HighlightText   =   0
            IMEMode         =   3
            MarginBottom    =   1
            MarginLeft      =   1
            MarginRight     =   1
            MarginTop       =   1
            MaxDate         =   2958465
            MinDate         =   -657434
            MousePointer    =   0
            MoveOnLRKey     =   0
            OLEDragMode     =   0
            OLEDropMode     =   0
            PromptChar      =   "_"
            ReadOnly        =   0
            ShowContextMenu =   -1
            ShowLiterals    =   0
            TabAction       =   0
            Text            =   "__/__/__"
            ValidateMode    =   0
            ValueVT         =   2010185729
            Value           =   2.12482833205922E-314
            CenturyMode     =   0
         End
         Begin TDBText6Ctl.TDBText TxtSinNum 
            Height          =   315
            Left            =   1350
            TabIndex        =   25
            Top             =   1605
            Width           =   3045
            _Version        =   65536
            _ExtentX        =   5371
            _ExtentY        =   556
            Caption         =   "Form1.frx":CAAF
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            DropDown        =   "Form1.frx":CB14
            Key             =   "Form1.frx":CB32
            BackColor       =   12648447
            EditMode        =   0
            ForeColor       =   -2147483640
            ReadOnly        =   0
            ShowContextMenu =   -1
            MarginLeft      =   1
            MarginRight     =   1
            MarginTop       =   1
            MarginBottom    =   1
            Enabled         =   -1
            MousePointer    =   0
            Appearance      =   1
            BorderStyle     =   1
            AlignHorizontal =   0
            AlignVertical   =   0
            MultiLine       =   0
            ScrollBars      =   0
            PasswordChar    =   ""
            AllowSpace      =   -1
            Format          =   ""
            FormatMode      =   1
            AutoConvert     =   -1
            ErrorBeep       =   0
            MaxLength       =   30
            LengthAsByte    =   0
            Text            =   ""
            Furigana        =   0
            HighlightText   =   0
            IMEMode         =   0
            IMEStatus       =   0
            DropWndWidth    =   0
            DropWndHeight   =   0
            ScrollBarMode   =   0
            MoveOnLRKey     =   0
            OLEDragMode     =   0
            OLEDropMode     =   0
         End
         Begin TDBText6Ctl.TDBText TxtSinAut 
            Height          =   285
            Left            =   1350
            TabIndex        =   24
            Top             =   1275
            Width           =   1965
            _Version        =   65536
            _ExtentX        =   3466
            _ExtentY        =   503
            Caption         =   "Form1.frx":CB76
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            DropDown        =   "Form1.frx":CBDB
            Key             =   "Form1.frx":CBF9
            BackColor       =   12648447
            EditMode        =   0
            ForeColor       =   -2147483640
            ReadOnly        =   0
            ShowContextMenu =   -1
            MarginLeft      =   1
            MarginRight     =   1
            MarginTop       =   1
            MarginBottom    =   1
            Enabled         =   -1
            MousePointer    =   0
            Appearance      =   1
            BorderStyle     =   1
            AlignHorizontal =   0
            AlignVertical   =   0
            MultiLine       =   0
            ScrollBars      =   0
            PasswordChar    =   ""
            AllowSpace      =   -1
            Format          =   ""
            FormatMode      =   1
            AutoConvert     =   -1
            ErrorBeep       =   0
            MaxLength       =   15
            LengthAsByte    =   0
            Text            =   ""
            Furigana        =   0
            HighlightText   =   0
            IMEMode         =   0
            IMEStatus       =   0
            DropWndWidth    =   0
            DropWndHeight   =   0
            ScrollBarMode   =   0
            MoveOnLRKey     =   0
            OLEDragMode     =   0
            OLEDropMode     =   0
         End
         Begin TDBDate6Ctl.TDBDate TxtSinFecRecep 
            Height          =   315
            Left            =   1350
            TabIndex        =   32
            Top             =   3075
            Width           =   1245
            _Version        =   65536
            _ExtentX        =   2196
            _ExtentY        =   556
            Calendar        =   "Form1.frx":CC3D
            Caption         =   "Form1.frx":CD40
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            DropDown        =   "Form1.frx":CDA5
            Keys            =   "Form1.frx":CDC3
            Spin            =   "Form1.frx":CE21
            AlignHorizontal =   0
            AlignVertical   =   0
            Appearance      =   1
            BackColor       =   12648447
            BorderStyle     =   1
            BtnPositioning  =   0
            ClipMode        =   0
            CursorPosition  =   0
            DataProperty    =   0
            DisplayFormat   =   "dd/mm/yy"
            EditMode        =   0
            Enabled         =   -1
            ErrorBeep       =   0
            FirstMonth      =   4
            ForeColor       =   -2147483640
            Format          =   "dd/mm/yy"
            HighlightText   =   0
            IMEMode         =   3
            MarginBottom    =   1
            MarginLeft      =   1
            MarginRight     =   1
            MarginTop       =   1
            MaxDate         =   2958465
            MinDate         =   -657434
            MousePointer    =   0
            MoveOnLRKey     =   0
            OLEDragMode     =   0
            OLEDropMode     =   0
            PromptChar      =   "_"
            ReadOnly        =   0
            ShowContextMenu =   -1
            ShowLiterals    =   0
            TabAction       =   0
            Text            =   "__/__/__"
            ValidateMode    =   0
            ValueVT         =   2010185729
            Value           =   2.12482833205922E-314
            CenturyMode     =   0
         End
         Begin TDBText6Ctl.TDBText TxtMatriculaSiniestro 
            Height          =   315
            Left            =   1350
            TabIndex        =   23
            Top             =   945
            Width           =   1455
            _Version        =   65536
            _ExtentX        =   2566
            _ExtentY        =   556
            Caption         =   "Form1.frx":CE49
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            DropDown        =   "Form1.frx":CEAE
            Key             =   "Form1.frx":CECC
            BackColor       =   12648447
            EditMode        =   0
            ForeColor       =   -2147483640
            ReadOnly        =   0
            ShowContextMenu =   -1
            MarginLeft      =   1
            MarginRight     =   1
            MarginTop       =   1
            MarginBottom    =   1
            Enabled         =   -1
            MousePointer    =   0
            Appearance      =   1
            BorderStyle     =   1
            AlignHorizontal =   0
            AlignVertical   =   0
            MultiLine       =   0
            ScrollBars      =   0
            PasswordChar    =   ""
            AllowSpace      =   -1
            Format          =   ""
            FormatMode      =   1
            AutoConvert     =   -1
            ErrorBeep       =   0
            MaxLength       =   10
            LengthAsByte    =   0
            Text            =   ""
            Furigana        =   0
            HighlightText   =   0
            IMEMode         =   0
            IMEStatus       =   0
            DropWndWidth    =   0
            DropWndHeight   =   0
            ScrollBarMode   =   0
            MoveOnLRKey     =   0
            OLEDragMode     =   0
            OLEDropMode     =   0
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            Caption         =   "Criterio de Caja"
            Height          =   255
            Index           =   2
            Left            =   120
            TabIndex        =   202
            Top             =   2820
            Width           =   1200
         End
         Begin VB.Label Label42 
            Alignment       =   1  'Right Justify
            Caption         =   "Matrícula"
            Height          =   255
            Left            =   135
            TabIndex        =   176
            Top             =   1065
            Width           =   1185
         End
         Begin VB.Label Label18 
            Alignment       =   1  'Right Justify
            Caption         =   "Fecha Recepción"
            Height          =   255
            Index           =   1
            Left            =   30
            TabIndex        =   146
            Top             =   3135
            Width           =   1275
         End
         Begin VB.Label Label25 
            Alignment       =   1  'Right Justify
            Caption         =   "Dto"
            Height          =   255
            Left            =   390
            TabIndex        =   99
            Top             =   2475
            Width           =   915
         End
         Begin VB.Label Label24 
            Alignment       =   1  'Right Justify
            Caption         =   "Nº Autorización"
            Height          =   255
            Left            =   150
            TabIndex        =   98
            Top             =   1365
            Width           =   1185
         End
         Begin VB.Label Label23 
            Alignment       =   1  'Right Justify
            Caption         =   "Descripción"
            Height          =   255
            Left            =   60
            TabIndex        =   97
            Top             =   3360
            Width           =   885
         End
         Begin VB.Label Label22 
            Alignment       =   1  'Right Justify
            Caption         =   "Importe Total"
            Height          =   255
            Left            =   2370
            TabIndex        =   96
            Top             =   2835
            Width           =   975
         End
         Begin VB.Label Label21 
            Alignment       =   1  'Right Justify
            Caption         =   "Importe Iva"
            Height          =   255
            Left            =   2400
            TabIndex        =   95
            Top             =   2415
            Width           =   915
         End
         Begin VB.Label Label20 
            Alignment       =   1  'Right Justify
            Caption         =   "Importe Base"
            Height          =   255
            Left            =   300
            TabIndex        =   94
            Top             =   2115
            Width           =   1005
         End
         Begin VB.Label Label19 
            Alignment       =   1  'Right Justify
            Caption         =   "% IVA"
            Height          =   255
            Left            =   2820
            TabIndex        =   93
            Top             =   2055
            Width           =   495
         End
         Begin VB.Label Label18 
            Alignment       =   1  'Right Justify
            Caption         =   "Fecha"
            Height          =   255
            Index           =   0
            Left            =   810
            TabIndex        =   92
            Top             =   660
            Width           =   465
         End
         Begin VB.Label Label17 
            Alignment       =   1  'Right Justify
            Caption         =   "Nº Factura"
            Height          =   255
            Left            =   510
            TabIndex        =   91
            Top             =   1725
            Width           =   795
         End
         Begin VB.Label Label16 
            Alignment       =   1  'Right Justify
            Caption         =   "NIF"
            Height          =   255
            Left            =   900
            TabIndex        =   90
            Top             =   300
            Width           =   375
         End
      End
      Begin VB.Frame FraDetMantenimiento 
         Caption         =   "Detalle de Factura"
         Enabled         =   0   'False
         Height          =   5070
         Left            =   -74940
         TabIndex        =   66
         Top             =   5040
         Width           =   4575
         Begin VB.TextBox TxtDetBase 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   345
            Left            =   1140
            TabIndex        =   157
            Top             =   1710
            Width           =   3315
         End
         Begin VB.TextBox TxtDetCodDesglose 
            Alignment       =   2  'Center
            BackColor       =   &H00C0FFC0&
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   1470
            Locked          =   -1  'True
            MaxLength       =   30
            ScrollBars      =   2  'Vertical
            TabIndex        =   19
            TabStop         =   0   'False
            Top             =   690
            Width           =   915
         End
         Begin VB.TextBox TxtDetDescripcion 
            Alignment       =   2  'Center
            BackColor       =   &H00C0FFC0&
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   120
            Locked          =   -1  'True
            MaxLength       =   30
            ScrollBars      =   2  'Vertical
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   1260
            Width           =   4365
         End
         Begin VB.CommandButton CmdDesglose 
            Enabled         =   0   'False
            Height          =   315
            Left            =   2490
            Style           =   1  'Graphical
            TabIndex        =   20
            ToolTipText     =   "Seleccionar Desglose"
            Top             =   690
            Width           =   315
         End
         Begin MSAdodcLib.Adodc AdoMantenimiento 
            Height          =   345
            Left            =   2475
            Top             =   4140
            Visible         =   0   'False
            Width           =   1785
            _ExtentX        =   3149
            _ExtentY        =   609
            ConnectMode     =   0
            CursorLocation  =   3
            IsolationLevel  =   -1
            ConnectionTimeout=   15
            CommandTimeout  =   30
            CursorType      =   3
            LockType        =   3
            CommandType     =   8
            CursorOptions   =   0
            CacheSize       =   50
            MaxRecords      =   0
            BOFAction       =   0
            EOFAction       =   0
            ConnectStringType=   1
            Appearance      =   1
            BackColor       =   -2147483643
            ForeColor       =   -2147483640
            Orientation     =   0
            Enabled         =   -1
            Connect         =   ""
            OLEDBString     =   ""
            OLEDBFile       =   ""
            DataSourceName  =   ""
            OtherAttributes =   ""
            UserName        =   ""
            Password        =   ""
            RecordSource    =   ""
            Caption         =   "Adodc1"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            _Version        =   393216
         End
         Begin TrueOleDBGrid80.TDBGrid GrdMantenimiento 
            Bindings        =   "Form1.frx":CF10
            Height          =   2580
            Left            =   30
            TabIndex        =   67
            Top             =   2100
            Width           =   4485
            _ExtentX        =   7911
            _ExtentY        =   4551
            _LayoutType     =   4
            _RowHeight      =   -2147483647
            _WasPersistedAsPixels=   0
            Columns(0)._VlistStyle=   0
            Columns(0)._MaxComboItems=   5
            Columns(0).Caption=   "Aut"
            Columns(0).DataField=   "NUM_AUTORIZACION"
            Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(1)._VlistStyle=   0
            Columns(1)._MaxComboItems=   5
            Columns(1).Caption=   "Cod"
            Columns(1).DataField=   "COD_DESGLOSE"
            Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(2)._VlistStyle=   0
            Columns(2)._MaxComboItems=   5
            Columns(2).Caption=   "Descripcion"
            Columns(2).DataField=   "DESCRIPCION"
            Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(3)._VlistStyle=   0
            Columns(3)._MaxComboItems=   5
            Columns(3).Caption=   "Base"
            Columns(3).DataField=   "BASE"
            Columns(3).NumberFormat=   "Fixed"
            Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns.Count   =   4
            Splits(0)._UserFlags=   0
            Splits(0).RecordSelectorWidth=   503
            Splits(0)._SavedRecordSelectors=   -1  'True
            Splits(0)._GSX_SAVERECORDSELECTORS=   0
            Splits(0).DividerColor=   13160660
            Splits(0).SpringMode=   0   'False
            Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
            Splits(0)._ColumnProps(0)=   "Columns.Count=4"
            Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
            Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
            Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
            Splits(0)._ColumnProps(4)=   "Column(0).Order=1"
            Splits(0)._ColumnProps(5)=   "Column(1).Width=2725"
            Splits(0)._ColumnProps(6)=   "Column(1).DividerColor=0"
            Splits(0)._ColumnProps(7)=   "Column(1)._WidthInPix=2646"
            Splits(0)._ColumnProps(8)=   "Column(1).Order=4"
            Splits(0)._ColumnProps(9)=   "Column(2).Width=2725"
            Splits(0)._ColumnProps(10)=   "Column(2).DividerColor=0"
            Splits(0)._ColumnProps(11)=   "Column(2)._WidthInPix=2646"
            Splits(0)._ColumnProps(12)=   "Column(2).Order=2"
            Splits(0)._ColumnProps(13)=   "Column(3).Width=2725"
            Splits(0)._ColumnProps(14)=   "Column(3).DividerColor=0"
            Splits(0)._ColumnProps(15)=   "Column(3)._WidthInPix=2646"
            Splits(0)._ColumnProps(16)=   "Column(3)._ColStyle=514"
            Splits(0)._ColumnProps(17)=   "Column(3).Order=3"
            Splits.Count    =   1
            PrintInfos(0)._StateFlags=   0
            PrintInfos(0).Name=   "piInternal 0"
            PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=Tahoma"
            PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=Tahoma"
            PrintInfos(0).PageHeaderHeight=   0
            PrintInfos(0).PageFooterHeight=   0
            PrintInfos.Count=   1
            AllowUpdate     =   0   'False
            DefColWidth     =   0
            HeadLines       =   1
            FootLines       =   1
            MultipleLines   =   0
            CellTipsWidth   =   0
            DeadAreaBackColor=   13160660
            RowDividerColor =   13160660
            RowSubDividerColor=   13160660
            DirectionAfterEnter=   1
            DirectionAfterTab=   1
            MaxRows         =   250000
            ViewColumnCaptionWidth=   0
            ViewColumnWidth =   0
            _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
            _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=3,.valignment=0,.bgcolor=&H80000005&"
            _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
            _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
            _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=0,.bold=0,.fontsize=825,.italic=0"
            _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
            _StyleDefs(5)   =   ":id=0,.fontname=Tahoma"
            _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bgcolor=&H80000018&,.bold=0,.fontsize=825"
            _StyleDefs(7)   =   ":id=1,.italic=0,.underline=0,.strikethrough=0,.charset=0"
            _StyleDefs(8)   =   ":id=1,.fontname=Tahoma"
            _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
            _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=34"
            _StyleDefs(11)  =   "FooterStyle:id=3,.parent=1,.namedParent=35"
            _StyleDefs(12)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(13)  =   "SelectedStyle:id=6,.parent=1,.namedParent=36"
            _StyleDefs(14)  =   "EditorStyle:id=7,.parent=1"
            _StyleDefs(15)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=38"
            _StyleDefs(16)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=39"
            _StyleDefs(17)  =   "OddRowStyle:id=10,.parent=1,.namedParent=40"
            _StyleDefs(18)  =   "RecordSelectorStyle:id=11,.parent=2,.namedParent=41"
            _StyleDefs(19)  =   "FilterBarStyle:id=12,.parent=1,.namedParent=42"
            _StyleDefs(20)  =   "Splits(0).Style:id=13,.parent=1"
            _StyleDefs(21)  =   "Splits(0).CaptionStyle:id=22,.parent=4"
            _StyleDefs(22)  =   "Splits(0).HeadingStyle:id=14,.parent=2"
            _StyleDefs(23)  =   "Splits(0).FooterStyle:id=15,.parent=3"
            _StyleDefs(24)  =   "Splits(0).InactiveStyle:id=16,.parent=5"
            _StyleDefs(25)  =   "Splits(0).SelectedStyle:id=18,.parent=6"
            _StyleDefs(26)  =   "Splits(0).EditorStyle:id=17,.parent=7"
            _StyleDefs(27)  =   "Splits(0).HighlightRowStyle:id=19,.parent=8"
            _StyleDefs(28)  =   "Splits(0).EvenRowStyle:id=20,.parent=9"
            _StyleDefs(29)  =   "Splits(0).OddRowStyle:id=21,.parent=10"
            _StyleDefs(30)  =   "Splits(0).RecordSelectorStyle:id=23,.parent=11"
            _StyleDefs(31)  =   "Splits(0).FilterBarStyle:id=24,.parent=12"
            _StyleDefs(32)  =   "Splits(0).Columns(0).Style:id=28,.parent=13"
            _StyleDefs(33)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=14"
            _StyleDefs(34)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=15"
            _StyleDefs(35)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=17"
            _StyleDefs(36)  =   "Splits(0).Columns(1).Style:id=32,.parent=13"
            _StyleDefs(37)  =   "Splits(0).Columns(1).HeadingStyle:id=29,.parent=14"
            _StyleDefs(38)  =   "Splits(0).Columns(1).FooterStyle:id=30,.parent=15"
            _StyleDefs(39)  =   "Splits(0).Columns(1).EditorStyle:id=31,.parent=17"
            _StyleDefs(40)  =   "Splits(0).Columns(2).Style:id=46,.parent=13"
            _StyleDefs(41)  =   "Splits(0).Columns(2).HeadingStyle:id=43,.parent=14"
            _StyleDefs(42)  =   "Splits(0).Columns(2).FooterStyle:id=44,.parent=15"
            _StyleDefs(43)  =   "Splits(0).Columns(2).EditorStyle:id=45,.parent=17"
            _StyleDefs(44)  =   "Splits(0).Columns(3).Style:id=50,.parent=13,.alignment=1"
            _StyleDefs(45)  =   "Splits(0).Columns(3).HeadingStyle:id=47,.parent=14,.alignment=2"
            _StyleDefs(46)  =   "Splits(0).Columns(3).FooterStyle:id=48,.parent=15"
            _StyleDefs(47)  =   "Splits(0).Columns(3).EditorStyle:id=49,.parent=17"
            _StyleDefs(48)  =   "Named:id=33:Normal"
            _StyleDefs(49)  =   ":id=33,.parent=0"
            _StyleDefs(50)  =   "Named:id=34:Heading"
            _StyleDefs(51)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(52)  =   ":id=34,.wraptext=-1"
            _StyleDefs(53)  =   "Named:id=35:Footing"
            _StyleDefs(54)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(55)  =   "Named:id=36:Selected"
            _StyleDefs(56)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
            _StyleDefs(57)  =   "Named:id=37:Caption"
            _StyleDefs(58)  =   ":id=37,.parent=34,.alignment=2"
            _StyleDefs(59)  =   "Named:id=38:HighlightRow"
            _StyleDefs(60)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
            _StyleDefs(61)  =   "Named:id=39:EvenRow"
            _StyleDefs(62)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
            _StyleDefs(63)  =   "Named:id=40:OddRow"
            _StyleDefs(64)  =   ":id=40,.parent=33"
            _StyleDefs(65)  =   "Named:id=41:RecordSelector"
            _StyleDefs(66)  =   ":id=41,.parent=34"
            _StyleDefs(67)  =   "Named:id=42:FilterBar"
            _StyleDefs(68)  =   ":id=42,.parent=33"
         End
         Begin TDBText6Ctl.TDBText TxtDetAutorizacion 
            Height          =   315
            Left            =   1470
            TabIndex        =   18
            Top             =   225
            Width           =   1875
            _Version        =   65536
            _ExtentX        =   3307
            _ExtentY        =   556
            Caption         =   "Form1.frx":CF2F
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            DropDown        =   "Form1.frx":CF94
            Key             =   "Form1.frx":CFB2
            BackColor       =   12648447
            EditMode        =   0
            ForeColor       =   -2147483640
            ReadOnly        =   0
            ShowContextMenu =   -1
            MarginLeft      =   1
            MarginRight     =   1
            MarginTop       =   1
            MarginBottom    =   1
            Enabled         =   -1
            MousePointer    =   0
            Appearance      =   1
            BorderStyle     =   1
            AlignHorizontal =   0
            AlignVertical   =   0
            MultiLine       =   0
            ScrollBars      =   0
            PasswordChar    =   ""
            AllowSpace      =   -1
            Format          =   ""
            FormatMode      =   1
            AutoConvert     =   -1
            ErrorBeep       =   0
            MaxLength       =   15
            LengthAsByte    =   0
            Text            =   ""
            Furigana        =   0
            HighlightText   =   0
            IMEMode         =   0
            IMEStatus       =   0
            DropWndWidth    =   0
            DropWndHeight   =   0
            ScrollBarMode   =   0
            MoveOnLRKey     =   0
            OLEDragMode     =   0
            OLEDropMode     =   0
         End
         Begin VB.Label LblTotMan 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00E0FFFF&
            BorderStyle     =   1  'Fixed Single
            ForeColor       =   &H80000008&
            Height          =   285
            Left            =   3390
            TabIndex        =   159
            Top             =   4725
            Width           =   1125
         End
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            Caption         =   "Nº Autorización"
            Height          =   255
            Left            =   210
            TabIndex        =   71
            Top             =   345
            Width           =   1185
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            Caption         =   "Cod Desglose"
            Height          =   255
            Left            =   390
            TabIndex        =   70
            Top             =   780
            Width           =   1005
         End
         Begin VB.Label Label13 
            Alignment       =   1  'Right Justify
            Caption         =   "Descripción"
            Height          =   255
            Left            =   30
            TabIndex        =   69
            Top             =   1020
            Width           =   885
         End
         Begin VB.Line Line1 
            X1              =   120
            X2              =   4500
            Y1              =   615
            Y2              =   615
         End
         Begin VB.Line Line2 
            X1              =   90
            X2              =   4470
            Y1              =   1620
            Y2              =   1620
         End
         Begin VB.Label Label15 
            Alignment       =   1  'Right Justify
            Caption         =   "Importe Base"
            Height          =   255
            Left            =   120
            TabIndex        =   68
            Top             =   1800
            Width           =   1005
         End
      End
      Begin VB.CommandButton CmdManAlta 
         Height          =   400
         Left            =   -72960
         Style           =   1  'Graphical
         TabIndex        =   65
         ToolTipText     =   "Alta de Factura"
         Top             =   350
         Width           =   400
      End
      Begin VB.CommandButton CmdSinAlta 
         Height          =   400
         Left            =   1725
         Style           =   1  'Graphical
         TabIndex        =   46
         ToolTipText     =   "Alta de Factura"
         Top             =   390
         Width           =   400
      End
      Begin VB.CommandButton CmdManAceptar 
         Height          =   400
         Left            =   -71730
         Style           =   1  'Graphical
         TabIndex        =   12
         ToolTipText     =   "Aceptar"
         Top             =   350
         Width           =   400
      End
      Begin VB.CommandButton CmdManApartar 
         Height          =   400
         Left            =   -70860
         Style           =   1  'Graphical
         TabIndex        =   62
         ToolTipText     =   "Separar Factura por falta de datos o datos incorrectos"
         Top             =   350
         Width           =   400
      End
      Begin VB.Frame FraDetSin 
         Caption         =   "Detalle de Factura"
         Enabled         =   0   'False
         Height          =   5130
         Left            =   60
         TabIndex        =   107
         Top             =   5025
         Width           =   4575
         Begin VB.TextBox TxtDetSinNum 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF1D9&
            Height          =   315
            Left            =   1230
            TabIndex        =   115
            Top             =   2025
            Width           =   945
         End
         Begin MSAdodcLib.Adodc AdoSiniestros 
            Height          =   330
            Left            =   2025
            Top             =   4095
            Visible         =   0   'False
            Width           =   2325
            _ExtentX        =   4101
            _ExtentY        =   582
            ConnectMode     =   0
            CursorLocation  =   3
            IsolationLevel  =   -1
            ConnectionTimeout=   15
            CommandTimeout  =   30
            CursorType      =   3
            LockType        =   3
            CommandType     =   8
            CursorOptions   =   0
            CacheSize       =   50
            MaxRecords      =   0
            BOFAction       =   0
            EOFAction       =   0
            ConnectStringType=   1
            Appearance      =   1
            BackColor       =   -2147483643
            ForeColor       =   -2147483640
            Orientation     =   0
            Enabled         =   -1
            Connect         =   ""
            OLEDBString     =   ""
            OLEDBFile       =   ""
            DataSourceName  =   ""
            OtherAttributes =   ""
            UserName        =   ""
            Password        =   ""
            RecordSource    =   ""
            Caption         =   "AdoSiniestros"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            _Version        =   393216
         End
         Begin TDBText6Ctl.TDBText TxtDetSinAut 
            Height          =   315
            Left            =   1650
            TabIndex        =   108
            Top             =   210
            Width           =   1785
            _Version        =   65536
            _ExtentX        =   3149
            _ExtentY        =   556
            Caption         =   "Form1.frx":CFF6
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            DropDown        =   "Form1.frx":D05B
            Key             =   "Form1.frx":D079
            BackColor       =   12648447
            EditMode        =   0
            ForeColor       =   -2147483640
            ReadOnly        =   0
            ShowContextMenu =   -1
            MarginLeft      =   1
            MarginRight     =   1
            MarginTop       =   1
            MarginBottom    =   1
            Enabled         =   -1
            MousePointer    =   0
            Appearance      =   1
            BorderStyle     =   1
            AlignHorizontal =   0
            AlignVertical   =   0
            MultiLine       =   0
            ScrollBars      =   0
            PasswordChar    =   ""
            AllowSpace      =   -1
            Format          =   ""
            FormatMode      =   1
            AutoConvert     =   -1
            ErrorBeep       =   0
            MaxLength       =   15
            LengthAsByte    =   0
            Text            =   ""
            Furigana        =   0
            HighlightText   =   0
            IMEMode         =   0
            IMEStatus       =   0
            DropWndWidth    =   0
            DropWndHeight   =   0
            ScrollBarMode   =   0
            MoveOnLRKey     =   0
            OLEDragMode     =   0
            OLEDropMode     =   0
         End
         Begin VB.TextBox TxtDetSinDto 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Height          =   315
            Left            =   1680
            TabIndex        =   109
            Top             =   525
            Width           =   945
         End
         Begin VB.TextBox TxtDetSinHor 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00BFECFF&
            Height          =   315
            Left            =   1230
            TabIndex        =   112
            Top             =   1275
            Width           =   945
         End
         Begin VB.TextBox TxtDetSinMan 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00BFECFF&
            Height          =   315
            Left            =   1230
            TabIndex        =   110
            Top             =   930
            Width           =   945
         End
         Begin VB.TextBox TxtDetSinDtoMan 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00BFECFF&
            Height          =   315
            Left            =   3360
            TabIndex        =   111
            Top             =   930
            Width           =   945
         End
         Begin VB.TextBox TxtDetSinPie 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF1D9&
            Height          =   315
            Left            =   1230
            TabIndex        =   113
            Top             =   1710
            Width           =   945
         End
         Begin VB.TextBox TxtDetSinDtoPie 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF1D9&
            Height          =   315
            Left            =   3360
            TabIndex        =   114
            Top             =   1710
            Width           =   945
         End
         Begin VB.TextBox TxtDetSinRep 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Height          =   315
            Left            =   1230
            TabIndex        =   116
            Top             =   2460
            Width           =   945
         End
         Begin VB.TextBox TxtDetSinBase 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Height          =   315
            Left            =   3360
            TabIndex        =   117
            Top             =   2460
            Width           =   945
         End
         Begin VB.Label ResulPZ 
            ForeColor       =   &H000000C0&
            Height          =   285
            Left            =   3360
            TabIndex        =   155
            Top             =   2070
            Width           =   975
         End
         Begin VB.Label ResulMO 
            ForeColor       =   &H000000C0&
            Height          =   285
            Left            =   3360
            TabIndex        =   154
            Top             =   1365
            Width           =   975
         End
         Begin VB.Line Line5 
            X1              =   120
            X2              =   4440
            Y1              =   885
            Y2              =   885
         End
         Begin VB.Line Line4 
            X1              =   90
            X2              =   4410
            Y1              =   1650
            Y2              =   1650
         End
         Begin VB.Line Line3 
            X1              =   120
            X2              =   4440
            Y1              =   2400
            Y2              =   2400
         End
         Begin VB.Label Label37 
            Alignment       =   1  'Right Justify
            Caption         =   "Nº Piezas"
            Height          =   255
            Left            =   240
            TabIndex        =   51
            Top             =   2115
            Width           =   945
         End
         Begin VB.Label Label26 
            Alignment       =   1  'Right Justify
            Caption         =   "Nº Autorización"
            Height          =   255
            Left            =   510
            TabIndex        =   127
            Top             =   330
            Width           =   1125
         End
         Begin VB.Label Label27 
            Alignment       =   1  'Right Justify
            Caption         =   "Dto"
            Height          =   255
            Left            =   690
            TabIndex        =   126
            Top             =   615
            Width           =   915
         End
         Begin VB.Label Label28 
            Alignment       =   1  'Right Justify
            Caption         =   "Nº Horas"
            Height          =   255
            Left            =   480
            TabIndex        =   125
            Top             =   1335
            Width           =   705
         End
         Begin VB.Label Label29 
            Alignment       =   1  'Right Justify
            Caption         =   "Mano de Obra"
            Height          =   255
            Left            =   60
            TabIndex        =   124
            Top             =   1050
            Width           =   1125
         End
         Begin VB.Label Label30 
            Alignment       =   1  'Right Justify
            Caption         =   "Dto MO"
            Height          =   255
            Left            =   2610
            TabIndex        =   123
            Top             =   1020
            Width           =   705
         End
         Begin VB.Label Label31 
            Alignment       =   1  'Right Justify
            Caption         =   "Piezas"
            Height          =   255
            Left            =   60
            TabIndex        =   122
            Top             =   1800
            Width           =   1125
         End
         Begin VB.Label Label32 
            Alignment       =   1  'Right Justify
            Caption         =   "Dto Piezas"
            Height          =   255
            Left            =   2490
            TabIndex        =   121
            Top             =   1800
            Width           =   855
         End
         Begin VB.Label Label33 
            Alignment       =   1  'Right Justify
            Caption         =   "Reparacion"
            Height          =   255
            Left            =   270
            TabIndex        =   120
            Top             =   2580
            Width           =   915
         End
         Begin VB.Label Label34 
            Alignment       =   1  'Right Justify
            Caption         =   "Importe Base"
            Height          =   255
            Left            =   2310
            TabIndex        =   119
            Top             =   2580
            Width           =   1005
         End
      End
      Begin VB.Frame FraCabMantenimiento 
         Caption         =   "Cabecera de Factura"
         Enabled         =   0   'False
         Height          =   3960
         Left            =   -74940
         TabIndex        =   73
         Top             =   720
         Width           =   4575
         Begin VB.TextBox txtCriterioCaja 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Height          =   285
            Left            =   1350
            TabIndex        =   7
            Top             =   2670
            Width           =   345
         End
         Begin VB.CheckBox ChkRecMan 
            Alignment       =   1  'Right Justify
            Caption         =   "Esta factura estaba Rechazada ¿La Recupera?"
            Enabled         =   0   'False
            Height          =   555
            Left            =   2850
            TabIndex        =   160
            Top             =   750
            Visible         =   0   'False
            Width           =   1635
         End
         Begin VB.TextBox TxtFacIva 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Height          =   315
            Left            =   1350
            TabIndex        =   6
            Top             =   2325
            Width           =   945
         End
         Begin VB.TextBox TxtFacTotal 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Height          =   315
            Left            =   3360
            TabIndex        =   8
            Top             =   2670
            Width           =   945
         End
         Begin VB.TextBox TxtFacBase 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Height          =   315
            Left            =   1350
            TabIndex        =   4
            Top             =   1965
            Width           =   945
         End
         Begin VB.CommandButton CmdMaeEmpresas 
            Enabled         =   0   'False
            Height          =   315
            Left            =   3390
            Picture         =   "Form1.frx":D0BD
            Style           =   1  'Graphical
            TabIndex        =   104
            ToolTipText     =   "Seleccionar Desglose"
            Top             =   240
            Width           =   315
         End
         Begin VB.TextBox TxtNif 
            BackColor       =   &H00C0FFC0&
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   1350
            MaxLength       =   30
            ScrollBars      =   2  'Vertical
            TabIndex        =   103
            TabStop         =   0   'False
            Top             =   270
            Width           =   1965
         End
         Begin VB.ComboBox CmbIva 
            BackColor       =   &H00C0FFFF&
            Height          =   315
            ItemData        =   "Form1.frx":D207
            Left            =   3360
            List            =   "Form1.frx":D209
            TabIndex        =   5
            Top             =   1995
            Width           =   705
         End
         Begin VB.TextBox TxtFacDescripcion 
            Alignment       =   2  'Center
            BackColor       =   &H00C0FFFF&
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   90
            MaxLength       =   30
            ScrollBars      =   2  'Vertical
            TabIndex        =   10
            Top             =   3525
            Width           =   4365
         End
         Begin TDBDate6Ctl.TDBDate TxtFecFac 
            Height          =   315
            Left            =   1350
            TabIndex        =   0
            Top             =   585
            Width           =   1455
            _Version        =   65536
            _ExtentX        =   2566
            _ExtentY        =   556
            Calendar        =   "Form1.frx":D20B
            Caption         =   "Form1.frx":D30E
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            DropDown        =   "Form1.frx":D373
            Keys            =   "Form1.frx":D391
            Spin            =   "Form1.frx":D3EF
            AlignHorizontal =   0
            AlignVertical   =   0
            Appearance      =   1
            BackColor       =   12648447
            BorderStyle     =   1
            BtnPositioning  =   0
            ClipMode        =   0
            CursorPosition  =   0
            DataProperty    =   0
            DisplayFormat   =   "dd/mm/yy"
            EditMode        =   0
            Enabled         =   -1
            ErrorBeep       =   0
            FirstMonth      =   4
            ForeColor       =   -2147483640
            Format          =   "dd/mm/yy"
            HighlightText   =   0
            IMEMode         =   3
            MarginBottom    =   1
            MarginLeft      =   1
            MarginRight     =   1
            MarginTop       =   1
            MaxDate         =   2958465
            MinDate         =   -657434
            MousePointer    =   0
            MoveOnLRKey     =   0
            OLEDragMode     =   0
            OLEDropMode     =   0
            PromptChar      =   "_"
            ReadOnly        =   0
            ShowContextMenu =   -1
            ShowLiterals    =   0
            TabAction       =   0
            Text            =   "__/__/__"
            ValidateMode    =   0
            ValueVT         =   2010185729
            Value           =   2.12482833205922E-314
            CenturyMode     =   0
         End
         Begin TDBText6Ctl.TDBText TxtFacNumero 
            Height          =   315
            Left            =   1350
            TabIndex        =   3
            Top             =   1635
            Width           =   2925
            _Version        =   65536
            _ExtentX        =   5159
            _ExtentY        =   556
            Caption         =   "Form1.frx":D417
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            DropDown        =   "Form1.frx":D47C
            Key             =   "Form1.frx":D49A
            BackColor       =   12648447
            EditMode        =   0
            ForeColor       =   -2147483640
            ReadOnly        =   0
            ShowContextMenu =   -1
            MarginLeft      =   1
            MarginRight     =   1
            MarginTop       =   1
            MarginBottom    =   1
            Enabled         =   -1
            MousePointer    =   0
            Appearance      =   1
            BorderStyle     =   1
            AlignHorizontal =   0
            AlignVertical   =   0
            MultiLine       =   0
            ScrollBars      =   0
            PasswordChar    =   ""
            AllowSpace      =   -1
            Format          =   ""
            FormatMode      =   1
            AutoConvert     =   -1
            ErrorBeep       =   0
            MaxLength       =   30
            LengthAsByte    =   0
            Text            =   ""
            Furigana        =   0
            HighlightText   =   0
            IMEMode         =   0
            IMEStatus       =   0
            DropWndWidth    =   0
            DropWndHeight   =   0
            ScrollBarMode   =   0
            MoveOnLRKey     =   0
            OLEDragMode     =   0
            OLEDropMode     =   0
         End
         Begin TDBText6Ctl.TDBText TxtFacAutorizacion 
            Height          =   315
            Left            =   1350
            TabIndex        =   2
            Top             =   1290
            Width           =   1455
            _Version        =   65536
            _ExtentX        =   2566
            _ExtentY        =   556
            Caption         =   "Form1.frx":D4DE
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            DropDown        =   "Form1.frx":D543
            Key             =   "Form1.frx":D561
            BackColor       =   12648447
            EditMode        =   0
            ForeColor       =   -2147483640
            ReadOnly        =   0
            ShowContextMenu =   -1
            MarginLeft      =   1
            MarginRight     =   1
            MarginTop       =   1
            MarginBottom    =   1
            Enabled         =   -1
            MousePointer    =   0
            Appearance      =   1
            BorderStyle     =   1
            AlignHorizontal =   0
            AlignVertical   =   0
            MultiLine       =   0
            ScrollBars      =   0
            PasswordChar    =   ""
            AllowSpace      =   -1
            Format          =   ""
            FormatMode      =   1
            AutoConvert     =   -1
            ErrorBeep       =   0
            MaxLength       =   15
            LengthAsByte    =   0
            Text            =   ""
            Furigana        =   0
            HighlightText   =   0
            IMEMode         =   0
            IMEStatus       =   0
            DropWndWidth    =   0
            DropWndHeight   =   0
            ScrollBarMode   =   0
            MoveOnLRKey     =   0
            OLEDragMode     =   0
            OLEDropMode     =   0
         End
         Begin TDBDate6Ctl.TDBDate TxtManFecRecep 
            Height          =   315
            Left            =   1320
            TabIndex        =   9
            Top             =   3000
            Width           =   1245
            _Version        =   65536
            _ExtentX        =   2196
            _ExtentY        =   556
            Calendar        =   "Form1.frx":D5A5
            Caption         =   "Form1.frx":D6A8
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            DropDown        =   "Form1.frx":D70D
            Keys            =   "Form1.frx":D72B
            Spin            =   "Form1.frx":D789
            AlignHorizontal =   0
            AlignVertical   =   0
            Appearance      =   1
            BackColor       =   12648447
            BorderStyle     =   1
            BtnPositioning  =   0
            ClipMode        =   0
            CursorPosition  =   0
            DataProperty    =   0
            DisplayFormat   =   "dd/mm/yy"
            EditMode        =   0
            Enabled         =   -1
            ErrorBeep       =   0
            FirstMonth      =   4
            ForeColor       =   -2147483640
            Format          =   "dd/mm/yy"
            HighlightText   =   0
            IMEMode         =   3
            MarginBottom    =   1
            MarginLeft      =   1
            MarginRight     =   1
            MarginTop       =   1
            MaxDate         =   2958465
            MinDate         =   -657434
            MousePointer    =   0
            MoveOnLRKey     =   0
            OLEDragMode     =   0
            OLEDropMode     =   0
            PromptChar      =   "_"
            ReadOnly        =   0
            ShowContextMenu =   -1
            ShowLiterals    =   0
            TabAction       =   0
            Text            =   "__/__/__"
            ValidateMode    =   0
            ValueVT         =   2010185729
            Value           =   2.12482833205922E-314
            CenturyMode     =   0
         End
         Begin TDBText6Ctl.TDBText TxtMatricula 
            Height          =   315
            Left            =   1350
            TabIndex        =   1
            Top             =   960
            Width           =   1455
            _Version        =   65536
            _ExtentX        =   2566
            _ExtentY        =   556
            Caption         =   "Form1.frx":D7B1
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            DropDown        =   "Form1.frx":D816
            Key             =   "Form1.frx":D834
            BackColor       =   12648447
            EditMode        =   0
            ForeColor       =   -2147483640
            ReadOnly        =   0
            ShowContextMenu =   -1
            MarginLeft      =   1
            MarginRight     =   1
            MarginTop       =   1
            MarginBottom    =   1
            Enabled         =   -1
            MousePointer    =   0
            Appearance      =   1
            BorderStyle     =   1
            AlignHorizontal =   0
            AlignVertical   =   0
            MultiLine       =   0
            ScrollBars      =   0
            PasswordChar    =   ""
            AllowSpace      =   -1
            Format          =   ""
            FormatMode      =   1
            AutoConvert     =   -1
            ErrorBeep       =   0
            MaxLength       =   10
            LengthAsByte    =   0
            Text            =   ""
            Furigana        =   0
            HighlightText   =   0
            IMEMode         =   0
            IMEStatus       =   0
            DropWndWidth    =   0
            DropWndHeight   =   0
            ScrollBarMode   =   0
            MoveOnLRKey     =   0
            OLEDragMode     =   0
            OLEDropMode     =   0
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            Caption         =   "Criterio de Caja"
            Height          =   255
            Index           =   1
            Left            =   120
            TabIndex        =   201
            Top             =   2685
            Width           =   1200
         End
         Begin VB.Label Label41 
            Alignment       =   1  'Right Justify
            Caption         =   "Matrícula"
            Height          =   255
            Left            =   135
            TabIndex        =   175
            Top             =   1065
            Width           =   1185
         End
         Begin VB.Label Label18 
            Alignment       =   1  'Right Justify
            Caption         =   "Fecha Recepción"
            Height          =   255
            Index           =   2
            Left            =   45
            TabIndex        =   174
            Top             =   3009
            Width           =   1230
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            Caption         =   "NIF"
            Height          =   255
            Left            =   900
            TabIndex        =   82
            Top             =   330
            Width           =   375
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            Caption         =   "Nº Factura"
            Height          =   255
            Left            =   480
            TabIndex        =   81
            Top             =   1755
            Width           =   795
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            Caption         =   "Fecha"
            Height          =   255
            Left            =   810
            TabIndex        =   80
            Top             =   675
            Width           =   465
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            Caption         =   "% IVA"
            Height          =   255
            Left            =   2820
            TabIndex        =   79
            Top             =   2115
            Width           =   495
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            Caption         =   "Importe Base"
            Height          =   255
            Left            =   300
            TabIndex        =   78
            Top             =   2085
            Width           =   1005
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            Caption         =   "Importe Iva"
            Height          =   255
            Left            =   330
            TabIndex        =   77
            Top             =   2385
            Width           =   915
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            Caption         =   "Importe Total"
            Height          =   255
            Index           =   0
            Left            =   2340
            TabIndex        =   76
            Top             =   2685
            Width           =   975
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            Caption         =   "Descripción"
            Height          =   255
            Left            =   60
            TabIndex        =   75
            Top             =   3285
            Width           =   885
         End
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            Caption         =   "Nº Autorización"
            Height          =   255
            Left            =   135
            TabIndex        =   74
            Top             =   1410
            Width           =   1185
         End
      End
      Begin VB.Label Label51 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         Caption         =   "F2 Muestra Cond Eco"
         ForeColor       =   &H00FF0000&
         Height          =   330
         Left            =   1215
         TabIndex        =   198
         Top             =   4770
         Width           =   1605
      End
      Begin VB.Label LblSumaBase 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0FF&
         ForeColor       =   &H00FF0000&
         Height          =   285
         Left            =   135
         TabIndex        =   181
         Top             =   4770
         Width           =   975
      End
      Begin VB.Label Label40 
         Caption         =   "Registros en la Consulta"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   -73830
         TabIndex        =   171
         Top             =   9810
         Width           =   2265
      End
      Begin VB.Label LblTotalRegistrosConsulta 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFC0C0&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -71490
         TabIndex        =   170
         Top             =   9765
         Width           =   1005
      End
   End
   Begin C1SizerLibCtl.C1Elastic Fondo 
      Height          =   10080
      Left            =   4740
      TabIndex        =   50
      TabStop         =   0   'False
      Top             =   555
      Width           =   12375
      _cx             =   21828
      _cy             =   17780
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Enabled         =   -1  'True
      Appearance      =   4
      MousePointer    =   0
      Version         =   801
      BackColor       =   -2147483633
      ForeColor       =   -2147483630
      FloodColor      =   6553600
      ForeColorDisabled=   -2147483631
      Caption         =   ""
      Align           =   0
      AutoSizeChildren=   8
      BorderWidth     =   6
      ChildSpacing    =   4
      Splitter        =   0   'False
      FloodDirection  =   0
      FloodPercent    =   0
      CaptionPos      =   1
      WordWrap        =   -1  'True
      MaxChildSize    =   0
      MinChildSize    =   0
      TagWidth        =   0
      TagPosition     =   0
      Style           =   0
      TagSplit        =   2
      PicturePos      =   4
      CaptionStyle    =   0
      ResizeFonts     =   0   'False
      GridRows        =   1
      GridCols        =   2
      Frame           =   3
      FrameStyle      =   0
      FrameWidth      =   1
      FrameColor      =   -2147483628
      FrameShadow     =   -2147483632
      FloodStyle      =   1
      _GridInfo       =   $"Form1.frx":D878
      AccessibleName  =   ""
      AccessibleDescription=   ""
      AccessibleValue =   ""
      AccessibleRole  =   9
      Begin AxView.scnAxView AxView 
         Height          =   9900
         Left            =   3855
         TabIndex        =   168
         Top             =   90
         Width           =   8430
         _ExtentX        =   14870
         _ExtentY        =   17463
      End
      Begin C1SizerLibCtl.C1Elastic C1Elastic3 
         Height          =   9900
         Left            =   90
         TabIndex        =   52
         TabStop         =   0   'False
         Top             =   90
         Width           =   3705
         _cx             =   6535
         _cy             =   17463
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Enabled         =   -1  'True
         Appearance      =   4
         MousePointer    =   0
         Version         =   801
         BackColor       =   -2147483633
         ForeColor       =   -2147483630
         FloodColor      =   6553600
         ForeColorDisabled=   -2147483631
         Caption         =   ""
         Align           =   0
         AutoSizeChildren=   8
         BorderWidth     =   6
         ChildSpacing    =   4
         Splitter        =   0   'False
         FloodDirection  =   0
         FloodPercent    =   0
         CaptionPos      =   1
         WordWrap        =   -1  'True
         MaxChildSize    =   0
         MinChildSize    =   0
         TagWidth        =   0
         TagPosition     =   0
         Style           =   0
         TagSplit        =   2
         PicturePos      =   4
         CaptionStyle    =   0
         ResizeFonts     =   0   'False
         GridRows        =   3
         GridCols        =   1
         Frame           =   3
         FrameStyle      =   4
         FrameWidth      =   1
         FrameColor      =   -2147483628
         FrameShadow     =   -2147483632
         FloodStyle      =   1
         _GridInfo       =   $"Form1.frx":D8BD
         AccessibleName  =   ""
         AccessibleDescription=   ""
         AccessibleValue =   ""
         AccessibleRole  =   9
         Begin VB.DriveListBox Drive1 
            Height          =   315
            Left            =   90
            TabIndex        =   172
            Top             =   90
            Width           =   3525
         End
         Begin VB.DirListBox Dir1 
            Height          =   3465
            Left            =   90
            TabIndex        =   53
            Top             =   495
            Width           =   3525
         End
         Begin VB.Frame Frame3 
            BorderStyle     =   0  'None
            Caption         =   "Frame3"
            Height          =   5715
            Left            =   90
            TabIndex        =   135
            Top             =   4095
            Width           =   3525
            Begin VB.CommandButton CmdSustituirImagen 
               Caption         =   "Sustituir Imagen Seleccionada"
               Height          =   285
               Left            =   0
               TabIndex        =   199
               Top             =   5130
               Width           =   2715
            End
            Begin VB.CommandButton CmdBorrarFichero 
               Caption         =   "Borrar Fichero"
               Height          =   285
               Left            =   0
               TabIndex        =   178
               Top             =   5445
               Width           =   2715
            End
            Begin VB.CommandButton CmdRecuentoTif 
               Caption         =   "Recuento de Tif sin indexar en el directorio"
               Height          =   720
               Index           =   2
               Left            =   405
               Picture         =   "Form1.frx":D90C
               TabIndex        =   177
               ToolTipText     =   "Recuento de Tif sin Indexar"
               Top             =   4005
               Visible         =   0   'False
               Width           =   1350
            End
            Begin TrueOleDBGrid80.TDBGrid GrdFicheros 
               Bindings        =   "Form1.frx":DC16
               Height          =   5130
               Left            =   0
               TabIndex        =   136
               Top             =   0
               Width           =   3495
               _ExtentX        =   6165
               _ExtentY        =   9049
               _LayoutType     =   4
               _RowHeight      =   -2147483647
               _WasPersistedAsPixels=   0
               Columns(0)._VlistStyle=   4
               Columns(0)._MaxComboItems=   5
               Columns(0).Caption=   "X"
               Columns(0).DataField=   "ELIGE"
               Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
               Columns(1)._VlistStyle=   0
               Columns(1)._MaxComboItems=   5
               Columns(1).Caption=   "NOMBRE"
               Columns(1).DataField=   "NOMBREFICHERO"
               Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
               Columns.Count   =   2
               Splits(0)._UserFlags=   0
               Splits(0).RecordSelectorWidth=   503
               Splits(0)._SavedRecordSelectors=   -1  'True
               Splits(0)._GSX_SAVERECORDSELECTORS=   0
               Splits(0).DividerColor=   13160660
               Splits(0).SpringMode=   0   'False
               Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
               Splits(0)._ColumnProps(0)=   "Columns.Count=2"
               Splits(0)._ColumnProps(1)=   "Column(0).Width=529"
               Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
               Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=450"
               Splits(0)._ColumnProps(4)=   "Column(0)._ColStyle=1"
               Splits(0)._ColumnProps(5)=   "Column(0).Order=1"
               Splits(0)._ColumnProps(6)=   "Column(1).Width=4815"
               Splits(0)._ColumnProps(7)=   "Column(1).DividerColor=0"
               Splits(0)._ColumnProps(8)=   "Column(1)._WidthInPix=4736"
               Splits(0)._ColumnProps(9)=   "Column(1).Order=2"
               Splits.Count    =   1
               PrintInfos(0)._StateFlags=   0
               PrintInfos(0).Name=   "piInternal 0"
               PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=Tahoma"
               PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=Tahoma"
               PrintInfos(0).PageHeaderHeight=   0
               PrintInfos(0).PageFooterHeight=   0
               PrintInfos.Count=   1
               DefColWidth     =   0
               HeadLines       =   1
               FootLines       =   1
               MultipleLines   =   0
               CellTipsWidth   =   0
               DeadAreaBackColor=   13160660
               RowDividerColor =   13160660
               RowSubDividerColor=   13160660
               DirectionAfterEnter=   1
               DirectionAfterTab=   1
               MaxRows         =   250000
               ViewColumnCaptionWidth=   0
               ViewColumnWidth =   0
               _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
               _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=3,.valignment=0,.bgcolor=&H80000005&"
               _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
               _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
               _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=79,.bold=0,.fontsize=825,.italic=0"
               _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
               _StyleDefs(5)   =   ":id=0,.fontname=Tahoma"
               _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33"
               _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
               _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=34"
               _StyleDefs(9)   =   "FooterStyle:id=3,.parent=1,.namedParent=35"
               _StyleDefs(10)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
               _StyleDefs(11)  =   "SelectedStyle:id=6,.parent=1,.namedParent=36"
               _StyleDefs(12)  =   "EditorStyle:id=7,.parent=1"
               _StyleDefs(13)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=38"
               _StyleDefs(14)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=39"
               _StyleDefs(15)  =   "OddRowStyle:id=10,.parent=1,.namedParent=40"
               _StyleDefs(16)  =   "RecordSelectorStyle:id=11,.parent=2,.namedParent=41"
               _StyleDefs(17)  =   "FilterBarStyle:id=12,.parent=1,.namedParent=42"
               _StyleDefs(18)  =   "Splits(0).Style:id=13,.parent=1"
               _StyleDefs(19)  =   "Splits(0).CaptionStyle:id=22,.parent=4"
               _StyleDefs(20)  =   "Splits(0).HeadingStyle:id=14,.parent=2"
               _StyleDefs(21)  =   "Splits(0).FooterStyle:id=15,.parent=3"
               _StyleDefs(22)  =   "Splits(0).InactiveStyle:id=16,.parent=5"
               _StyleDefs(23)  =   "Splits(0).SelectedStyle:id=18,.parent=6"
               _StyleDefs(24)  =   "Splits(0).EditorStyle:id=17,.parent=7"
               _StyleDefs(25)  =   "Splits(0).HighlightRowStyle:id=19,.parent=8"
               _StyleDefs(26)  =   "Splits(0).EvenRowStyle:id=20,.parent=9"
               _StyleDefs(27)  =   "Splits(0).OddRowStyle:id=21,.parent=10"
               _StyleDefs(28)  =   "Splits(0).RecordSelectorStyle:id=23,.parent=11"
               _StyleDefs(29)  =   "Splits(0).FilterBarStyle:id=24,.parent=12"
               _StyleDefs(30)  =   "Splits(0).Columns(0).Style:id=28,.parent=13,.alignment=2"
               _StyleDefs(31)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=14"
               _StyleDefs(32)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=15"
               _StyleDefs(33)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=17"
               _StyleDefs(34)  =   "Splits(0).Columns(1).Style:id=32,.parent=13"
               _StyleDefs(35)  =   "Splits(0).Columns(1).HeadingStyle:id=29,.parent=14"
               _StyleDefs(36)  =   "Splits(0).Columns(1).FooterStyle:id=30,.parent=15"
               _StyleDefs(37)  =   "Splits(0).Columns(1).EditorStyle:id=31,.parent=17"
               _StyleDefs(38)  =   "Named:id=33:Normal"
               _StyleDefs(39)  =   ":id=33,.parent=0"
               _StyleDefs(40)  =   "Named:id=34:Heading"
               _StyleDefs(41)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
               _StyleDefs(42)  =   ":id=34,.wraptext=-1"
               _StyleDefs(43)  =   "Named:id=35:Footing"
               _StyleDefs(44)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
               _StyleDefs(45)  =   "Named:id=36:Selected"
               _StyleDefs(46)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
               _StyleDefs(47)  =   "Named:id=37:Caption"
               _StyleDefs(48)  =   ":id=37,.parent=34,.alignment=2"
               _StyleDefs(49)  =   "Named:id=38:HighlightRow"
               _StyleDefs(50)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
               _StyleDefs(51)  =   "Named:id=39:EvenRow"
               _StyleDefs(52)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
               _StyleDefs(53)  =   "Named:id=40:OddRow"
               _StyleDefs(54)  =   ":id=40,.parent=33"
               _StyleDefs(55)  =   "Named:id=41:RecordSelector"
               _StyleDefs(56)  =   ":id=41,.parent=34"
               _StyleDefs(57)  =   "Named:id=42:FilterBar"
               _StyleDefs(58)  =   ":id=42,.parent=33"
               _StyleDefs(59)  =   "Named:id=43:EnAzul"
               _StyleDefs(60)  =   ":id=43,.parent=42,.bgcolor=&HE8BDB3&"
               _StyleDefs(61)  =   "Named:id=44:EnRojo"
               _StyleDefs(62)  =   ":id=44,.parent=43,.bgcolor=&HCACFF7&"
            End
         End
         Begin VB.FileListBox File1 
            Height          =   5550
            Left            =   90
            TabIndex        =   54
            Top             =   4095
            Width           =   3525
         End
      End
   End
   Begin VB.Label LblRuta 
      Height          =   285
      Left            =   9630
      TabIndex        =   173
      Top             =   0
      Width           =   3705
   End
   Begin VB.Label LblMotivo 
      BackColor       =   &H008080FF&
      Height          =   210
      Left            =   9630
      TabIndex        =   153
      Top             =   315
      Visible         =   0   'False
      Width           =   5055
   End
   Begin VB.Label Label39 
      Alignment       =   2  'Center
      BackColor       =   &H00CACFF7&
      Caption         =   "Rechazada"
      Height          =   255
      Index           =   2
      Left            =   7290
      TabIndex        =   145
      Top             =   10320
      Width           =   1095
   End
   Begin VB.Label Label39 
      Alignment       =   2  'Center
      BackColor       =   &H00E8BDB2&
      Caption         =   "Indexada"
      Height          =   255
      Index           =   1
      Left            =   6090
      TabIndex        =   144
      Top             =   10320
      Width           =   1095
   End
   Begin VB.Label Label39 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      Caption         =   "a Indexar"
      Height          =   255
      Index           =   0
      Left            =   4830
      TabIndex        =   143
      Top             =   10320
      Width           =   1095
   End
End
Attribute VB_Name = "FrmFacturas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
 Dim CambioDirectorio           As Boolean
 Dim VerOrigen                  As Boolean
 Dim IdFacturaMantenimiento     As Double
 Dim IdFacturaSiniestro         As Double
 Dim IdDetalleMantenimiento     As Double
 Dim IdDetalleSiniestro         As Double
 Dim AccionMant                 As String
 Dim AccionSin                  As String
 Dim AccionDetMan               As String
 Dim AccionDetSin               As String
 Dim Terminar                   As Boolean
 Dim IdRuta                     As Double
 Public LoRechazo               As Boolean
 Public IdUsuario               As Double
 Dim advertido As Boolean
 Dim NoCambia As Boolean
 Dim TabAnt As Integer
 Dim Indice As Integer
 Dim Rechazar As Boolean
 Dim Error As Boolean
 Dim VengoDetalle As Boolean
 Public Modifica As Boolean

Private Sub AdoConsultas_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
    Dim Rs As New ADODB.Recordset
    Dim Rs2 As New ADODB.Recordset
    Dim Ima As String
    Dim Tabla As String
    Dim TipoFactura As String
    If OptTipo(0).value = True Then
        TipoFactura = "M"
    Else
        TipoFactura = "S"
    End If
    Frame4.Visible = True
    If AdoConsultas.Recordset.RecordCount = 0 Then
        Exit Sub
    End If
    Rs.Open "SELECT count(*) FROM TIF WHERE IDFACTURA=" & AdoConsultas.Recordset.Fields("IDFACTURA") & " and tipofactura='" & TipoFactura & "'", Cn, 3, 1
        lblpag3.Caption = Rs(0)
    Rs.Close
    Rs.Open "SELECT * FROM TIF WHERE IDFACTURA=" & AdoConsultas.Recordset.Fields("IDFACTURA") & "  and tipofactura='" & TipoFactura & "' order by npag", Cn, 3, 1
    If Rs.EOF = False Then
        lblpag1.Caption = "1"
        If Rs!IDOC = "S" Or IsNull(Rs!IDOC) Then
            If TipoFactura = "M" Then
                Rs2.Open "select * from e_obje00  where idficha=" & AdoConsultas.Recordset.Fields("IDFACTURA") & " and idtbl<>2 and idtbl<>3", Cn, 3, 1
                If Rs2.EOF = False Then
                    If Rs2!idvol = 1 Then
                      Tabla = "VOL_MANTENIMIENTOS"
                    ElseIf Rs2!idvol = 4 Then
                       Tabla = "VOL_RECHA_MANT"
                    End If
                End If
                Rs2.Close
            ElseIf TipoFactura = "S" Then
                Rs2.Open "select * from e_obje00  where idficha=" & AdoConsultas.Recordset.Fields("IDFACTURA") & " and idtbl<>1 and idtbl<>4", Cn, 3, 1
                   If Rs2.EOF Then
                        MsgBox ("Las imagenes no se encuentra en la tabla de objetos")
                        Exit Sub
                   Else
                        If Rs2!idvol = 1 Then
                           Tabla = "VOL_SINIESTROS"
                        ElseIf Rs2!idvol = 2 Then
                           Tabla = "VOL_SINIESTROS"
                        ElseIf Rs2!idvol = 3 Then
                            Tabla = "VOL_RECHA_SIN"
                        End If
                    End If
                Rs2.Close
            End If
            Ima = IDOC.ImagenObjeto(Tabla, AdoConsultas.Recordset.Fields("IDFACTURA"), 1)
            LblRuta.Caption = Ima
            AxView.Visualizar "Visualizador", Ima
        Else
            Ima = Rs!RutaOrigen & Rs!NOMBREFICHERO
            AxView.Visualizar "Visualizador", Ima
            LblRuta.Caption = ""
        End If
        CmdAgregarImagen.Enabled = True
        CmdBorraUna.Enabled = True
        CmdBorraTodo.Enabled = True

    Else
        'Frame4.Visible = False
        CmdBorraUna.Enabled = False
        CmdBorraTodo.Enabled = False
        CmdAgregarImagen.Enabled = True
        lblpag1 = "0"
        lblpag3 = "0"
        
        AxView.Visualizar "Visualizador", ""
    End If
        
    Rs.Close
        
End Sub

Private Sub AdoFicheros_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
Dim Camino As String

    If Not AdoFicheros.Recordset.EOF Then
        'If LCase(Right(AdoFicheros.Recordset.Fields("nombreFICHERO"), 3)) = "tif" Then
            'Visualizamos el fichero a tratar
            'Camino = Dir1.Path
            Camino = AdoFicheros.Recordset.Fields("rutaorigen")
            Camino = Camino & IIf(right(Camino, 1) = "\", "", "\") & AdoFicheros.Recordset.Fields("nombreFICHERO")
            AxView.Visualizar "Visualizador", Camino
        'End If
    End If
End Sub

Private Sub AdoMantenimiento_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
 On Error Resume Next
    ACajasDetMant
Dim Rs As ADODB.Recordset
    Set Rs = AdoMantenimiento.Recordset.Clone
    LblTotMan = 0
    Do Until Rs.EOF
        LblTotMan = LblTotMan + Rs!Base
        Rs.MoveNext
    Loop
    LblTotMan = format(LblTotMan, "###0.00")
    Rs.Close
    Set Rs = Nothing
End Sub



Private Sub ChkZoom_Click()
    If ChkZoom.value = Unchecked Then
        'Quitamos el zoom
        AxView.CrearZoom 0
    End If
End Sub


Private Sub CmbIva_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys Chr(9)
End Sub

Private Sub CmbSinIva_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys Chr(9)
End Sub

Private Sub CmdAgregarImagen_Click()
Dim Rs As ADODB.Recordset
Dim Archi As String
Dim Tabla As String
Dim Archivo As String
Dim IdFac As Double
Dim Rech As String
Dim Rs2 As New ADODB.Recordset
Dim I As Double
Dim FicheroExiste As String
Dim TipoFactura As String

If OptTipo(0).value = True Then
    IdFacturaMantenimiento = AdoConsultas.Recordset.Fields("idfactura")
    TipoFactura = "M"
    IdFacturaSiniestro = -1
ElseIf OptTipo(1).value = True Then
    IdFacturaSiniestro = AdoConsultas.Recordset.Fields("idfactura")
    TipoFactura = "S"
    IdFacturaMantenimiento = -1
Else
    If TabFacturas.Tab = 0 Then
        IdFacturaMantenimiento = AdoConsultas.Recordset.Fields("idfactura")
        TipoFactura = "M"
        IdFacturaSiniestro = -1
    ElseIf TabFacturas.Tab = 1 Then
        IdFacturaSiniestro = AdoConsultas.Recordset.Fields("idfactura")
        TipoFactura = "S"
        IdFacturaMantenimiento = -1
    End If
End If

If IdFacturaMantenimiento <> -1 Then
    Rs2.Open "SELECT * FROM FACTURAS_MANTENIMIENTO WHERE IDFACTURA=" & IdFacturaMantenimiento, Cn, 3, 1
        Rech = Rs2!Rechazada
    Rs2.Close
    Rs2.Open "select count (*) from tif where idfactura=" & IdFacturaMantenimiento & " and tipofactura='M'", Cn, 3, 1
        I = Rs2(0)
    Rs2.Close
Else
    Rs2.Open "SELECT * FROM FACTURAS_siniestro WHERE IDFACTURA=" & IdFacturaSiniestro, Cn, 3, 1
        Rech = Rs2!Rechazada
    Rs2.Close
    Rs2.Open "select count (*) from tif where idfactura=" & IdFacturaSiniestro & " and tipofactura='S'", Cn, 3, 1
        I = Rs2(0)
    Rs2.Close

End If
AdoFicheros.Recordset.Update
    Set Rs = New ADODB.Recordset
    Rs.Open "select * from auxiliar" & IdUsuario & " where elige<>0", Cn, 3, 1
    If Rs.EOF Then
        MsgBox "DEBE SELECCIONAR LA IMAGEN A AGREGAR"
    Else
        Do Until Rs.EOF
            I = I + 1
            Archivo = Rs!RutaOrigen & "\" & Rs!NOMBREFICHERO
            If Rech = "S" Then
                Archi = "R"
            Else
                Archi = "T"
            End If
            Cn.Execute "UPDATE AUXILIAR" & IdUsuario & " SET ESTADO='" & Archi & "', ELIGE=0,npag=" & I & " WHERE id=" & Rs!ID
            
            If TipoFactura = "M" Then
                Cn.Execute "update TIF set estado='" & Archi & "', IDUSUARIO=" & IdUsuario & ", IDFACTURA=" & IdFacturaMantenimiento & ",TIPOFACTURA='M',FECHA= getdate(),idoc='N', npag=" & I & "  where IDFICHERO=" & Rs!IDFICHERO
                IdFac = IdFacturaMantenimiento
            ElseIf TipoFactura = "S" Then
                Cn.Execute "update TIF set estado='" & Archi & "', IDUSUARIO=" & IdUsuario & ", IDFACTURA=" & IdFacturaSiniestro & ",TIPOFACTURA='S',FECHA=getdate(),idoc='N',npag=" & I & " where IDFICHERO=" & Rs!IDFICHERO
                IdFac = IdFacturaSiniestro
            End If
            Rs.MoveNext
        Loop
        Rs.Close
        AdoFicheros.Refresh
        'CmdAgregarImagen.Enabled = False
    End If
    
    On Error Resume Next
    AdoFicheros.RecordSource = "select * from auxiliar" & IdUsuario & " order by nombrefichero"
    AdoFicheros.Refresh
    
    Dim R As New ADODB.Recordset
    AdoFicheros.Refresh
    R.Open "select max(id) from auxiliar" & IdUsuario & " where estado<>'I'", Cn, 3, 1
        On Error Resume Next
        AdoFicheros.Recordset.Move R(0), 0
    R.Close
    
    Rs.Open "select count(*) from tif where idfactura=" & IdFac & " AND TIPOFACTURA='" & TipoFactura & "'", Cn, 3, 1
        lblpag3.Caption = Rs(0)
    Rs.Close
    
    lblpag1.Caption = lblpag3.Caption
    Dim Ima As String
    Rs.Open "select * from tif where idfactura=" & IdFac & " and npag=" & CDbl(lblpag1.Caption) & " AND TIPOFACTURA='" & TipoFactura & "'", Cn, 3, 1
    Ima = Rs!RutaOrigen & Rs!NOMBREFICHERO
    AxView.Visualizar "Visualizador", Ima
    Rs.Close

End Sub



Private Sub CmdAltaCondEco_Click()
    FrmGestionCondEco.Show 1
End Sub

Private Sub CmdAyuda_Click(Index As Integer)
    FrmAyuda.Show vbModal
End Sub

Private Sub CmdBorrarFichero_Click()
Dim Respuesta As Double
Dim Rs As New ADODB.Recordset
Dim Ima As String
Rs.Open "select * from auxiliar" & IdUsuario & " where elige<>0", Cn, 3, 1
If Rs.EOF Then
    MsgBox "DEBE SELECCIONAR LA IMAGEN A ELIMINAR"
Else
    If Rs!Estado <> "I" Then
        MsgBox ("El fichero se encuentra indexado")
        Exit Sub
    End If
    Respuesta = MsgBox("Va a eliminar el fichero definitivamente.¿Esta seguro?", vbYesNo)
    If Respuesta = 6 Then
        Respuesta = MsgBox("El fichero no se podra recuperar.¿Esta seguro de que desea borralo definitivamente?", vbYesNo)
        If Respuesta = 6 Then
                AxView.Visualizar "Visualizador", ""
            Do While Not Rs.EOF
                Ima = Rs!RutaOrigen & Rs!NOMBREFICHERO
                Kill Ima
                Ima = ""
                Cn.Execute "delete from tif where idfichero=" & Rs!IDFICHERO
                Cn.Execute "delete from auxiliar" & IdUsuActivo & " where id=" & Rs!ID
            Rs.MoveNext
            Loop
            Rs.Close
            AdoFicheros.Refresh
        End If
    End If
End If
End Sub

Private Sub CmdBorraTodo_Click()
Dim Tabla As String
Dim Rs As New ADODB.Recordset
Dim Rs3 As New ADODB.Recordset
Dim Pagina As Integer
Dim Ima As String
Dim Rs2 As New ADODB.Recordset
Dim Respuesta As Integer
Dim ID As Double
Dim Fich As String
Dim Exten As String
Dim I As Integer
Dim IdFactura As Double
Dim TipoFactura As String

    If AdoConsultas.Recordset.Fields("RECHAZADA") = "S" Then
        Tabla = IIf(TabFacturas.Tab = 0, "VOL_MANTENIMIENTOS", "VOL_SINIESTROS")
    Else
        Tabla = IIf(TabFacturas.Tab = 0, "VOL_MANTENIMIENTOS", "VOL_SINIESTROS")
    End If
    
    If Eliminar = True Then
        Respuesta = 6
    Else
        Respuesta = MsgBox("Va a borrar definitivamente TODAS las imagenes asociadas a esta factura. ¿Esta seguro de que desea hacerlo?", vbYesNo)
    End If
    IdFactura = AdoConsultas.Recordset.Fields("IDFACTURA")
    If OptTipo(0).value = True Then
        TipoFactura = "M"
    ElseIf OptTipo(1).value = True Then
        TipoFactura = "S"
    Else
        If TabFacturas.Tab = 0 Then
            TipoFactura = "M"
        ElseIf TabFacturas.Tab = 1 Then
            TipoFactura = "S"
        End If
    End If
    
    If Respuesta = 7 Then
        Exit Sub
    Else
        Rs3.Open "select * from tif where idfactura=" & IdFactura & " and tipofactura='" & TipoFactura & "'", Cn, 3, 1
        If Rs3.EOF = False Then
            If Rs3!IDOC = "S" Then
                Rs.Open "select * from e_obje00 where idficha=" & AdoConsultas.Recordset.Fields("IDFACTURA"), Cn, 3, 1
                    Pagina = CInt(lblpag1)
                Do While Not Rs.EOF
                    Ima = IDOC.ImagenObjeto(Tabla, AdoConsultas.Recordset.Fields("IDFACTURA"), Pagina)
                    AxView.Visualizar "Visualizador", ""
                    On Error Resume Next
                    Kill Ima
                    Ima = ""
                    Pagina = Pagina + 1
                    If Pagina = CInt(lblpag3) + 1 Then Exit Do
                    Rs.MoveNext
                Loop
            Rs.Close
            IDOC.BorrarUD Tabla, AdoConsultas.Recordset.Fields("IDFACTURA"), 1, IDOC.PaginasUD(Tabla, AdoConsultas.Recordset.Fields("IDFACTURA"))
            If TipoFactura = "M" Then
                Rs2.Open "SELECT * FROM TIF WHERE IDFACTURA=" & IdFactura & " AND TIPOFACTURA='M'", Cn, 3, 1
                Do While Not Rs2.EOF
                    Cn.Execute "UPDATE  AUXILIAR" & IdUsuario & " SET ESTADO='I' , idobj=null,npag=null WHERE IDFICHERO=" & Rs2!IDFICHERO
                    Rs2.MoveNext
                Loop
                Rs2.Close
                Dim Sql As String
                Cn.Execute "UPDATE  TIF SET ESTADO='I' , idobj=null,idfactura=null,idusuario=" & IdUsuActivo & ",tipofactura=null,fecha=getdate(),npag=null,idoc='N' WHERE IDFACTURA=" & IdFactura & " AND TIPOFACTURA='M'"
            Else
                Rs2.Open "SELECT * FROM TIF WHERE IDFACTURA=" & IdFactura & " AND TIPOFACTURA='S'", Cn, 3, 1
                Do While Not Rs2.EOF
                    Cn.Execute "UPDATE  AUXILIAR" & IdUsuario & " SET ESTADO='I' , idobj=0 WHERE IDFICHERO=" & Rs2!IDFICHERO
                    Rs2.MoveNext
                Loop
                Rs2.Close
                Cn.Execute "UPDATE  TIF SET ESTADO='I' , idobj=null,idfactura=null,idusuario=" & IdUsuActivo & ",tipofactura=null,fecha=getdate(),npag=null,idoc='N'  WHERE IDFACTURA=" & IdFactura & " AND TIPOFACTURA='S'"
            End If
            Rs.Close
        Else
            Rs2.Open "SELECT * FROM TIF WHERE IDFACTURA=" & IdFactura & " AND TIPOFACTURA='" & TipoFactura & "'", Cn, 3, 1
            Do While Not Rs2.EOF
                Cn.Execute "UPDATE  AUXILIAR" & IdUsuario & " SET ESTADO='I' , idobj=0 WHERE IDFICHERO=" & Rs2!IDFICHERO
                Rs2.MoveNext
            Loop
            Rs2.Close
            Cn.Execute "UPDATE  TIF SET ESTADO='I' , idobj=null,idfactura=null,idusuario=" & IdUsuActivo & ",tipofactura=null,fecha=getdate(),npag=null,idoc='N'  WHERE IDFACTURA=" & IdFactura & " AND TIPOFACTURA='" & TipoFactura & "'"
        End If
        End If

        Rs3.Close
    End If
    
    
    Dim R As New ADODB.Recordset
    AdoFicheros.Refresh
    R.Open "select max(id) from auxiliar" & IdUsuario & " where estado<>'I'", Cn, 3, 1
        On Error Resume Next
        AdoFicheros.Recordset.Move R(0), 0
    R.Close
    AxView.Visualizar "Visualizador", ""
    lblpag1 = "0"
    lblpag3 = "0"
End Sub

Private Sub CmdBorraUna_Click()
Dim Tabla As String
Dim Rs As New ADODB.Recordset
Dim Rs2 As New ADODB.Recordset
Dim Ima As String
Dim Pagina As Integer
Dim ID As Double
Dim Fich As String
Dim Exten As String
Dim Respuesta As Integer
Dim TipoFactura As String
Dim IdFicha As Double
Dim II As Double
    If AdoConsultas.Recordset.Fields("RECHAZADA") = "S" Then
       Tabla = IIf(TabFacturas.Tab = 0, "VOL_MANTENIMIENTOS", "VOL_SINIESTROS")
    Else
        Tabla = IIf(TabFacturas.Tab = 0, "VOL_MANTENIMIENTOS", "VOL_SINIESTROS")
    End If
    If OptTipo(0).value = True Then
        TipoFactura = "M"
    Else
        TipoFactura = "S"
    End If
   
   Respuesta = MsgBox("Va a borrar definitivamente la imagen asociada a esta factura. ¿esta seguro de que desea hacerlo?", vbYesNo)
   If Respuesta = 7 Then
        Exit Sub
   Else
        Pagina = CDbl(lblpag1)
        IdFicha = AdoConsultas.Recordset.Fields("IDFACTURA")
        Rs2.Open "select * from tif where idfactura=" & AdoConsultas.Recordset.Fields("IDFACTURA") & " and npag=" & Pagina & " and tipofactura='" & TipoFactura & "'", Cn, 3, 1
        If Rs2!IDOC = "s" Or IsNull(Rs2!IDOC) Then
            Ima = IDOC.ImagenObjeto(Tabla, AdoConsultas.Recordset.Fields("IDFACTURA"), Pagina)
            Fich = right(Ima, 12)
            Fich = left(Fich, 8)
            Exten = right(Ima, 3)
            If TipoFactura = "M" Then
                Rs.Open "select * from e_obje00 where idficher='" & Fich & "' and exten='" & Exten & "' and idficha=" & AdoConsultas.Recordset.Fields("IDFACTURA"), Cn, 3, 1
                    Do While Not Rs.EOF
                        If Rs!idtbl = 4 Or Rs!idtbl = 1 Then
                            ID = Rs!IdObj
                            Rs.MoveNext
                        Else
                            Rs.MoveNext
                        End If
                    Loop
                Rs.Close
    
                Rs.Open "SELECT * FROM TIF WHERE IDFACTURA=" & AdoConsultas.Recordset.Fields("IDFACTURA") & " and tipofactura='M' and idobj=" & ID, Cn, 3, 1
                    On Error Resume Next
                    If Err.Number = 3021 Then
                        MsgBox ("No se encuentra el fichero para su actualizacion")
                    End If
                    Cn.Execute "update auxiliar" & IdUsuario & " set estado='I',IDOBJ=0,npag=null WHERE IDFICHERO=" & Rs!IDFICHERO
                Rs.Close
                Cn.Execute "UPDATE  TIF SET ESTADO='I' , idobj=null,idfactura=null,idusuario=" & IdUsuActivo & ",tipofactura=null,fecha=getdate(),npag=null,idoc='N' WHERE IDOBJ=" & ID & " And idfactura=" & AdoConsultas.Recordset.Fields("IDFACTURA") & " and tipofactura='M'"
            Else
                Rs.Open "select * from e_obje00 where idficher='" & Fich & "' and exten='" & Exten & "' and idficha=" & AdoConsultas.Recordset.Fields("IDFACTURA"), Cn, 3, 1
                    Do While Not Rs.EOF
                        If Rs!idtbl = 2 Or Rs!idtbl = 3 Then
                            ID = Rs!IdObj
                            Rs.MoveNext
                        Else
                            Rs.MoveNext
                        End If
                    Loop
                Rs.Close
                Rs.Open "SELECT * FROM TIF WHERE IDFACTURA=" & AdoConsultas.Recordset.Fields("IDFACTURA") & " and tipofactura='S' and idobj=" & ID, Cn, 3, 1
                    On Error Resume Next
                    Cn.Execute "update auxiliar" & IdUsuario & " set estado='I',IDOBJ=0,npag=null WHERE IDFICHERO=" & Rs!IDFICHERO
                Rs.Close
                Cn.Execute "UPDATE  TIF SET ESTADO='I' , idobj=null,idfactura=null,idusuario=" & IdUsuActivo & ",npag=null,idoc='N',tipofactura=getdate(),fecha=GETDATE() WHERE IDOBJ=" & ID & " And idfactura=" & AdoConsultas.Recordset.Fields("IDFACTURA") & " and tipofactura='S'"
            End If
            IDOC.BorrarUD Tabla, AdoConsultas.Recordset.Fields("IDFACTURA"), CDbl(lblpag1), CDbl(lblpag1)
            Pagina = CDbl(lblpag1)
            'AdoFicheros.Refresh
            Dim R As New ADODB.Recordset
            'AdoFicheros.Refresh
            'R.Open "select max(id) from auxiliar" & IdUsuario & " where estado<>'I'", Cn, 3, 1
            '    On Error Resume Next
            '    AdoFicheros.Recordset.Move R(0), 0
            'R.Close
            AxView.Visualizar "Visualizador", ""
            Kill Ima
            Ima = ""
            lblpag3.Caption = IDOC.PaginasUD(Tabla, AdoConsultas.Recordset.Fields("IDFACTURA"))
            'If TipoFactura = "M" Then
            '    OptTipo(0).value = True
            '    CmdBuscar_Click
            'ElseIf TipoFactura = "S" Then
            '    OptTipo(1).value = True
            '    CmdBuscar_Click
            'End If
            If CDbl(lblpag3.Caption) > 0 Then
                lblpag1.Caption = "1"
                Pagina = CDbl(lblpag1)
                Ima = IDOC.ImagenObjeto(Tabla, AdoConsultas.Recordset.Fields("IDFACTURA"), Pagina)
                AxView.Visualizar "Visualizador", Ima
            Else
                lblpag1.Caption = "0"
            End If
            Rs.Open "SELECT * FROM tif WHERE IDFACTURA=" & IdFicha & " AND TIPOFACTURA='" & TipoFactura & "' ORDER BY NPAG", Cn, 3, 1
            If Rs.EOF = False Then
                lblpag3.Caption = Rs.RecordCount
                II = 0
                Do Until Rs.EOF
                    II = II + 1
                    Cn.Execute "UPDATE tif SET NPAG=" & II & " WHERE IDfichero=" & Rs!IDFICHERO
                    Cn.Execute "UPDATE auxiliar" & IdUsuActivo & " SET NPAG=" & II & " WHERE IDfichero=" & Rs!IDFICHERO
                    Rs.MoveNext
                Loop
                Rs.Close
            End If
        Else
            Cn.Execute "update auxiliar" & IdUsuario & " set estado='I',IDOBJ=0,npag=null WHERE IDFICHERO=" & Rs2!IDFICHERO
            Cn.Execute "UPDATE  TIF SET ESTADO='I' , idobj=null,idfactura=null,idusuario=" & IdUsuActivo & ",npag=null,idoc='N',tipofactura=null,fecha=GETDATE() WHERE idfichero=" & Rs2!IDFICHERO & " And idfactura=" & IdFicha & " and tipofactura='" & TipoFactura & "'"
            Rs.Open "SELECT * FROM tif WHERE IDFACTURA=" & IdFicha & " AND TIPOFACTURA='" & TipoFactura & "' ORDER BY NPAG", Cn, 3, 1
            If Rs.EOF = False Then
                lblpag3.Caption = Rs.RecordCount
                II = 0
                Do Until Rs.EOF
                    II = II + 1
                    Cn.Execute "UPDATE tif SET NPAG=" & II & " WHERE IDfichero=" & Rs!IDFICHERO
                    Cn.Execute "UPDATE auxiliar" & IdUsuActivo & " SET NPAG=" & II & " WHERE IDfichero=" & Rs!IDFICHERO
                    Rs.MoveNext
                Loop
                Rs.Close
                lblpag1.Caption = "1"
                Pagina = CDbl(lblpag1)
                Rs.Open "SELECT * FROM tif WHERE IDFACTURA=" & IdFicha & " AND TIPOFACTURA='" & TipoFactura & "' AND NPAG=1", Cn, 3, 1
                Ima = Rs!RutaOrigen & Rs!NOMBREFICHERO
                AxView.Visualizar "Visualizador", Ima
                Rs.Close
            Else
                lblpag1.Caption = "0"
                lblpag3.Caption = "0"
                AxView.Visualizar "Visualizador", ""
            End If
        End If
        Rs2.Close
    End If

    On Error Resume Next
    AdoFicheros.RecordSource = "select * from auxiliar" & IdUsuario & " order by nombrefichero"
    AdoFicheros.Refresh
    
    AdoFicheros.Refresh
    R.Open "select max(id) from auxiliar" & IdUsuario & " where estado<>'I'", Cn, 3, 1
        On Error Resume Next
        AdoFicheros.Recordset.Move R(0), 0
    R.Close
    
    Rs.Open "select count(*) from tif where idfactura=" & IdFicha & " AND TIPOFACTURA='" & TipoFactura & "'", Cn, 3, 1
        lblpag3.Caption = Rs(0)
    Rs.Close
    
    lblpag1.Caption = lblpag3.Caption
    Rs.Open "select * from tif where idfactura=" & IdFicha & " and npag=" & CDbl(lblpag1.Caption) & " AND TIPOFACTURA='" & TipoFactura & "'", Cn, 3, 1
    Ima = Rs!RutaOrigen & Rs!NOMBREFICHERO
    AxView.Visualizar "Visualizador", Ima
    Rs.Close


End Sub

Private Sub CmdBuscar_Click()
 Dim Sql                As String
     
    If OptTipo(0).value = True Then
        Sql = "SELECT * FROM FACTURAS_MANTENIMIENTO WHERE NIF LIKE '%" & TxtConNif & "%' AND " & _
              "NUM_FACTURA LIKE '%" & TxtConNum & "%' AND NUM_AUTORIZACION LIKE '%" & TxtConAuto & "%' AND CLAVE LIKE '%" & TxtConClave & "%'  AND MATRICULA LIKE'%" & TxtConMatricula & "%' and  CRITERIOCAJA like'%" & txtCriterioCajaCon.text & "%'"
        GrdConsultas.Columns(6).DataField = "FECHARECEPCION"
    Else
        Sql = "SELECT * FROM FACTURAS_SINIESTRO WHERE NIF LIKE '%" & TxtConNif & "%' AND " & _
              "NUM_FACTURA LIKE '%" & TxtConNum & "%'  AND NUM_AUTORIZACION LIKE '%" & TxtConAuto & "%' AND CLAVE LIKE '%" & TxtConClave & "%' AND MATRICULA LIKE'%" & TxtConMatricula & "%' and  CRITERIOCAJA like '%" & txtCriterioCajaCon.text & "%'"
    End If
    
    If TxtConFecDes = "" = False Then Sql = Sql & "AND FECHA>='" & TxtConFecDes & "' "
    If TxtConFecHas = "" = False Then Sql = Sql & "AND FECHA<='" & TxtConFecHas & "' "
    AdoConsultas.RecordSource = Sql
    AdoConsultas.Refresh
    If AdoConsultas.Recordset.EOF Then
        MsgBox "No se encontraron resultados", vbInformation, "Consulta sin resultados"
        CmdVerConsulta.Enabled = False
    Else
        CmdVerConsulta.Enabled = True
    End If
    LblTotalRegistrosConsulta.Caption = GrdConsultas.ApproxCount
End Sub


Private Sub CmdCalc_Click(Index As Integer)
Dim DW As String
    DW = DirectorioWindows
    DW = DW & IIf(right(DW, 1) = "\", "", "\")
    If Len(Dir(DW & "calc.exe")) = 0 Then
        If Len(Dir(DW & "system32\calc.exe")) = 0 Then
            Exit Sub
        Else
            DW = DW & "system32\calc.exe"
        End If
    Else
            DW = DW & "calc.exe"
    End If
    Shell (DW)
End Sub

Private Sub CmdDesbloquear_Click()
    Cn.Execute "DELETE FROM BLOQUEO_ALTA"
    Cn.Execute "DELETE FROM BLOQUEO_MODIFICACION"
End Sub

Private Sub CmdDesglose_Click()
    FrmCodigoDesglose.Show vbModal
    TxtDetBase.SetFocus
End Sub

Private Sub CmdDetAceptar_Click()
    Select Case AccionDetMan
        Case "Alta"
            If ObligatoriosDetMan = "" Then
                    AltaDetMan
                    ModoReposoDetallesMantenimiento
                    CargaGrdMantenimiento IdFacturaMantenimiento
            Else
                MsgBox "No puede dejar en blanco el campo: " & ObligatoriosDetMan, vbInformation, "Introduzca valor"
            End If
            
            'Esta modificación la ha hecho Jesus xq daba error en el setfocus
            On Error Resume Next
            CmdDetAlta.SetFocus
            On Error GoTo 0
            
        Case "Modificacion"
            If ObligatoriosDetMan = "" Then
                ModifDetMant
                ModoReposoDetallesMantenimiento
                CargaGrdMantenimiento IdFacturaMantenimiento  'AdoConsultas.Recordset.Fields("IDFACTURA")
            Else
                MsgBox "No puede dejar en blanco el campo: " & ObligatoriosDetMan, vbInformation, "Introduzca valor"
            End If
    End Select
End Sub

Private Sub ACajasDetMant()
    TxtDetAutorizacion = AdoMantenimiento.Recordset.Fields("NUM_AUTORIZACION")
    TxtDetCodDesglose = AdoMantenimiento.Recordset.Fields("COD_DESGLOSE")
    TxtDetDescripcion = AdoMantenimiento.Recordset.Fields("DESCRIPCION")
    TxtDetBase = AdoMantenimiento.Recordset.Fields("BASE")
End Sub
Private Sub ModifDetMant()
'*** Realizamos una modificación de Detalle de Mantenimiento ***
 Dim Sql            As String
 
    ObjHerramientas.SubCambiarCaracter FrmFacturas, "'", "´"
    
    Sql = "UPDATE DETALLES_MANTENIMIENTO SET " & _
          "NUM_AUTORIZACION='" & TxtDetAutorizacion & "'," & _
          "COD_DESGLOSE=" & TxtDetCodDesglose & "," & _
          "DESCRIPCION='" & TxtDetDescripcion & "'," & _
          "BASE=" & Replace(TxtDetBase, ",", ".") & _
          " WHERE IDDETALLE=" & AdoMantenimiento.Recordset.Fields("IDDETALLE")
    Cn.Execute Sql
End Sub

Private Sub AltaDetMan()
'*** Realizamos un Alta de Detalle de Mantenimiento ***
 Dim Sql            As String
 Dim Dto            As Integer
 
    Dto = 0
    ObjHerramientas.SubCambiarCaracter FrmFacturas, "'", "´"
    If IdFacturaMantenimiento = -1 Then
        IdFacturaMantenimiento = "-" & IdUsuario
    ElseIf IdFacturaMantenimiento = "-" & IdUsuario Then
        IdFacturaMantenimiento = "-" & IdUsuario
    Else
        IdFacturaMantenimiento = IdFacturaMantenimiento
    End If
    Sql = "INSERT INTO DETALLES_MANTENIMIENTO (IDFACTURA,NUM_AUTORIZACION,COD_DESGLOSE,DESCRIPCION," & _
          "DTO,BASE) VALUES (" & IdFacturaMantenimiento & ",'" & _
          TxtDetAutorizacion & "'," & TxtDetCodDesglose & ",'" & TxtDetDescripcion & "'," & Dto & "," & _
          Replace(TxtDetBase, ",", ".") & ")"
'    Do Until Bloquea("DETALLES_MANTENIMIENTO", True)
'
'    Loop
    Cn.Execute Sql
'    Bloquea "DETALLES_MANTENIMIENTO", False
End Sub

Private Function ObligatoriosDetMan() As String
On Error Resume Next
    If TxtDetAutorizacion = "" Then
        ObligatoriosDetMan = "Número de Autorización"
        TxtDetAutorizacion.SetFocus
        Exit Function
    ElseIf TxtDetCodDesglose = "" Then
        ObligatoriosDetMan = "Código de Desglose"
        TxtDetCodDesglose.SetFocus
        Exit Function
    ElseIf TxtDetDescripcion = "" Then
        ObligatoriosDetMan = "Descripcion del Desglose"
        TxtDetDescripcion.SetFocus
        Exit Function
    ElseIf TxtDetBase = "" Then
        ObligatoriosDetMan = "Importe Base"
        TxtDetBase.SetFocus
        Exit Function
    End If
End Function

Private Sub CmdDetAlta_Click()
'*** Alta de Detalle de Matenimiento ***
 
'    IdDetalleMantenimiento = ObjHerramientas.FunAutoNumerico("DETALLES_MANTENIMIENTO")
'    If IdDetalleMantenimiento = -1 Then
'        MsgBox "No puede iniciar el Alta por concurrencia de Usuarios,vuelva a intentarlo", vbInformation, "Inténtelo de Nuevo"
'    Else
        If Len(TxtFacAutorizacion.text) <> 8 Then
            MsgBox "La autorizacion no tiene 8 digitos"
            Exit Sub
        End If
        ModoEdicionDetallesMantenimiento
        LimpiarDetMant
        TxtDetAutorizacion = TxtFacAutorizacion
        CmdDesglose_Click
        AccionDetMan = "Alta"
    'End If
End Sub

Private Sub CmdDetBaja_Click()
 Dim Sql            As String
    If AdoMantenimiento.Recordset.EOF Then
        MsgBox "No hay ningún registro seleccionado para poder ser borrado", vbInformation, "No se puede realizar el borrado"
        Exit Sub
    End If
    If MsgBox("¿Confirma el borrado de la línea de Detalle?", vbQuestion + vbYesNo, "Confirmación de borrado") = vbYes Then
        Sql = "DELETE FROM DETALLES_MANTENIMIENTO WHERE IDDETALLE=" & AdoMantenimiento.Recordset.Fields("IDDETALLE")
        Cn.Execute Sql
        CargaGrdMantenimiento IdFacturaMantenimiento
        ModoReposoDetallesMantenimiento
    End If
End Sub

Private Sub CmdDetCancelar_Click()
    LimpiarDetMant
    ModoReposoDetallesMantenimiento
End Sub

Private Sub CmdDetModificacion_Click()
     If AdoMantenimiento.Recordset.EOF Then
        MsgBox "No hay ningún registro seleccionado para poder ser modificado", vbInformation, "No se puede realizar la modificación"
        Exit Sub
    End If
    ModoEdicionDetallesMantenimiento
    CmdDetBaja.Enabled = True
    AccionDetMan = "Modificacion"
    TxtDetAutorizacion.SetFocus
End Sub

Private Sub CmdDetSinCancelar_Click()
    ModoReposoDetSin
    CargaGrdSiniestro IdFacturaSiniestro
End Sub

Private Sub CmdExcel_Click()
    FrmDesglose.Show vbModal
End Sub

Private Sub CmdExportar_Click()
    Dim Respuesta As Integer
    Respuesta = MsgBox("¿Ha realizado el chequeo de la BD?", vbYesNo)
    If Respuesta = 6 Then
        FrmExportacion.Show vbModal
    End If
End Sub

Private Sub CmdHerramientas_Click()
    FrmHerramientas.Visible = True
End Sub

Private Sub CmdMaeEmpresas_Click()
    FrmEmpresas.PrpTipoFactura = "M"
    FrmEmpresas.Show vbModal
End Sub

Private Sub CmdMaeEmpresas2_Click()
    FrmEmpresas.PrpTipoFactura = "S"
    FrmEmpresas.Show vbModal
    TxtSinFec.SetFocus
End Sub

Private Sub CmdMaeEmpresas3_Click()
    FrmEmpresas.PrpTipoFactura = "C"
    FrmEmpresas.Show vbModal
End Sub

Private Sub CmdManAceptar_Click()
Dim Rs As New ADODB.Recordset

            If TxtManFecRecep.text = "__/__/__" Then
                MsgBox ("El campo Fecha de Recepción es obligatorio, por favor rellenelo")
                TxtManFecRecep.SetFocus
                Exit Sub
            End If

        If TxtFacBase.text <> LblTotMan.Caption And AdoMantenimiento.Recordset.RecordCount > 0 Then
            If MsgBox("Los Totales de detalles(" & LblTotMan.Caption & " € )" & Chr(13) & " de la factura no coinciden con el base(" & TxtFacBase.text & " € )" & Chr(13) & "¿Desea grabar igual la factura?", vbCritical + vbYesNo, "Diferencia de Totales") = vbNo Then
                Exit Sub
            End If
        End If
    Select Case AccionMant
        Case "Alta"
            CambioDirectorio = True
            If ObligadosCabeceraMant = "" Then
                AdoFicheros.Recordset.MoveNext
                AdoFicheros.Recordset.MovePrevious
                Rs.Open "select count(*) from auxiliar" & IdUsuario & " where elige<>0", Cn, 3, 1
                    If Rs(0) = 0 Then
                        MsgBox ("No se puede grabar ninguna factura sin imagen asociada. Por favor seleccione la imagen a indexar con esta factura")
                        Exit Sub
                    End If
                Rs.Close
                If AdoMantenimiento.Recordset.RecordCount = 0 Then
                    If MsgBox("La Factura no tiene lineas de detalle, ¿Desea registrarla de todos modos?", vbQuestion + vbYesNo, "Factura sin Detalles") = vbYes Then
                        AltaMantenimiento
                        IndexarFactura
                        ModoReposoMantenimiento
                        LimpiarMantenimiento
                        LimpiarDetMant
                        IdFacturaMantenimiento = -1
                        CargaGrdMantenimiento -1
                        OptTipo(0).value = True
                        CmdBuscar_Click
                    End If
                Else
                    AltaMantenimiento
                    IndexarFactura
                    ModoReposoMantenimiento
                    LimpiarMantenimiento
                    LimpiarDetMant
                    CargaGrdMantenimiento -1985
                    IdFacturaMantenimiento = -1
                    OptTipo(0).value = True
                    CmdBuscar_Click
                End If
            Else
               MsgBox "No puede dejar en blanco el campo: " & ObligadosCabeceraMant, vbInformation, "Introduzca valor"
            End If
        Case "Modificacion"
'        Case "Modificar"
            If ObligadosCabeceraMant = "" Then
                If AdoMantenimiento.Recordset.RecordCount = 0 And ChkRecMan.value = 1 Then
                    If MsgBox("La Factura no tiene lineas de detalle, ¿Desea registrarla de todos modos?", vbQuestion + vbYesNo, "Factura sin Detalles") = vbYes Then
                        ModificacionMantenimiento
                        ModoReposoMantenimiento
                        LimpiarDetMant
                        LimpiarMantenimiento
                        OptTipo(0).value = True
                        'CmdBuscar_Click
                        IdFacturaMantenimiento = -1
                    End If
                Else
                    ModificacionMantenimiento
                    LimpiarDetMant
                    IdFacturaMantenimiento = -1
                    LimpiarMantenimiento
                    FrmEmpresas.Show 1
                    ModoEdicionMantenimiento
                    'ModoReposoMantenimiento
                    OptTipo(0).value = True
                    'CmdBuscar_Click
                    
                End If
            Else
               MsgBox "No puede dejar en blanco el campo: " & ObligadosCabeceraMant, vbInformation, "Introduzca valor"
            End If
        Case "Modificar"
            If ObligadosCabeceraMant = "" Then
                If AdoMantenimiento.Recordset.RecordCount = 0 And ChkRecMan.value = 1 Then
                    If MsgBox("La Factura no tiene lineas de detalle, ¿Desea registrarla de todos modos?", vbQuestion + vbYesNo, "Factura sin Detalles") = vbYes Then
                        ModificacionMantenimiento
                        ModoReposoMantenimiento
                        LimpiarDetMant
                        LimpiarMantenimiento
                        OptTipo(0).value = True
                        'CmdBuscar_Click
                        IdFacturaMantenimiento = -1
                    End If
                Else
                    ModificacionMantenimiento
                    LimpiarDetMant
                    IdFacturaMantenimiento = -1
                    LimpiarMantenimiento
                    FrmEmpresas.Show 1
                    ModoEdicionMantenimiento
                    'ModoReposoMantenimiento
                    OptTipo(0).value = True
                    'CmdBuscar_Click
                    
                End If
            Else
               MsgBox "No puede dejar en blanco el campo: " & ObligadosCabeceraMant, vbInformation, "Introduzca valor"
            End If
    
    End Select
    AdoFicheros.Refresh
    Dim R As New ADODB.Recordset
    AdoFicheros.Refresh
    R.Open "select max(id) from auxiliar" & IdUsuario & " where estado<>'I'", Cn, 3, 1
        On Error Resume Next
        AdoFicheros.Recordset.Move R(0), 0
    R.Close
    

End Sub
Private Function ObligadosCabeceraMant() As String
 If TxtNif.text = "" Then
    ObligadosCabeceraMant = "Nif"
    TxtNif.SetFocus
    Exit Function
 ElseIf TxtFecFac = "" Then
    ObligadosCabeceraMant = "Fecha de Factura"
    TxtFecFac.SetFocus
    Exit Function
 ElseIf TxtFacAutorizacion = "" Then
    ObligadosCabeceraMant = "Número de Autorización"
    TxtFacAutorizacion.SetFocus
    Exit Function
 ElseIf TxtFacNumero = "" Then
    ObligadosCabeceraMant = "Número de Factura"
    TxtFacNumero.SetFocus
    Exit Function
 ElseIf TxtFacBase = "" Then
    ObligadosCabeceraMant = "Importe Base"
    TxtFacBase.SetFocus
    Exit Function
 ElseIf TxtFacTotal = "" Then
    ObligadosCabeceraMant = "Importe Total"
    TxtFacTotal.SetFocus
    Exit Function
 ElseIf CmbIva.ListIndex = -1 Then
    ObligadosCabeceraMant = "% IVA"
    CmbIva.SetFocus
    Exit Function
 ElseIf TxtFacIva = "" Then
    ObligadosCabeceraMant = "Importe IVA"
    TxtFacIva.SetFocus
    Exit Function
 End If
End Function

Private Function DameIdNif(Nif As String) As Double
 Dim RsNif          As ADODB.Recordset
 Dim SqlNif         As String
 Dim IdNif          As Double
 
        'Sacamos el IdNif para incluirlo en la cadena de Insert
        SqlNif = "SELECT IDNIF FROM NIFS WHERE DESCRIPCION ='" & Nif & "'"
        Set RsNif = New ADODB.Recordset
        RsNif.Open SqlNif, Cn, adOpenStatic, adLockReadOnly
        If RsNif.EOF Then
            DameIdNif = -1
        Else
            DameIdNif = RsNif.Fields("IDNIF")
        End If
        RsNif.Close
        Set RsNif = Nothing
End Function

Private Sub AltaMantenimiento()
'*** Registamos una Factura de Matenimiento en la Base de Datos ***
 Dim Sql            As String
 Dim Dto            As Integer
 Dim Descripcion    As String
 Dim IdNif          As Double
 Dim Rs As New ADODB.Recordset
        
        
        Dto = 0
        Descripcion = TxtFacDescripcion
        If Descripcion = "" Then Descripcion = "Factura de Mantenimiento"
        ObjHerramientas.SubCambiarCaracter FrmFacturas, "'", "´"
        
        If Not IsNull(TxtManFecRecep) Then
        Sql = "INSERT INTO FACTURAS_MANTENIMIENTO (NUM_AUTORIZACION,FECHA,NUM_FACTURA," & _
              "DESCRIPCION,IVA,BASE,DTO,IMPORTE_IVA,TOTAL,RECHAZADA,NIF,CLAVE,IDUSUARIO,FECHARECEPCION,MATRICULA,CRITERIOCAJA) VALUES ('" & _
              TxtFacAutorizacion & "','" & TxtFecFac & "','" & _
              TxtFacNumero & "','" & Descripcion & "'," & Replace(CmbIva.text, ",", ".") & _
              "," & Replace(TxtFacBase, ",", ".") & "," & Dto & "," & Replace(TxtFacIva, ",", ".") & "," & _
              Replace(TxtFacTotal, ",", ".") & ",'N','" & _
              TxtNif & "','" & Clavex & "'," & IdUsuario & ",'" & TxtManFecRecep & "','" & TxtMatricula & "','" & txtCriterioCaja.text & "' )"
        Else
        Sql = "INSERT INTO FACTURAS_MANTENIMIENTO (NUM_AUTORIZACION,FECHA,NUM_FACTURA," & _
              "DESCRIPCION,IVA,BASE,DTO,IMPORTE_IVA,TOTAL,RECHAZADA,NIF,CLAVE,IDUSUARIO,MATRICULA,CRITERIOCAJA) VALUES ('" & _
              TxtFacAutorizacion & "','" & TxtFecFac & "','" & _
              TxtFacNumero & "','" & Descripcion & "'," & Replace(CmbIva.text, ",", ".") & _
              "," & Replace(TxtFacBase, ",", ".") & "," & Dto & "," & Replace(TxtFacIva, ",", ".") & "," & _
              Replace(TxtFacTotal, ",", ".") & ",'N','" & _
              TxtNif & "','" & Clavex & "'," & IdUsuario & ",'" & TxtMatricula & "','" & txtCriterioCaja.text & "')"
        
        End If
        'Do Until Bloquea("FACTURAS_MANTENIMIENTO", True)
        
        'Loop
        
        Cn.Execute Sql
        Rs.Open "select max(idfactura) from facturas_mantenimiento where num_autorizacion='" & TxtFacAutorizacion & "'", Cn, 3, 1
            IdFacturaMantenimiento = Rs(0)
        Rs.Close
        Cn.Execute "update detalles_mantenimiento set idfactura=" & IdFacturaMantenimiento & " where num_autorizacion='" & TxtFacAutorizacion & "' and idfactura=-" & IdUsuario
'        'Bloquea "FACTURAS_MANTENIMIENTO", False
'    'Marcamos esta Factura como Terminada ("T")
'    IdRuta = DameIdRuta
'    Sql = "UPDATE FICHEROS SET ESTADO='T' WHERE IDRUTA=" & IdRuta & " AND LISTINDEX=" & File1.ListIndex
'    Cn.Execute Sql
'    'Pasamos a la siguiente
'    File1.ListIndex = DameListIndex(DameIdRuta)
'    If File1.ListIndex = -1 Then
'        'No quedan Ficheros a Tratar en la Carpeta
'        MsgBox "Todos los ficheros de esta carpeta han sido o estan siendo tratados y no queda ninguno por tratar", vbInformation, "No quedan Ficheros a tratar"
'    End If
End Sub

Private Sub ModificacionMantenimiento()
'*** Modifcamos una Factura de Mantenimiento ***
 Dim Sql            As String
 Dim Descripcion    As String
 Dim IdNif          As Double
 Dim IPag As Double
 Dim I As Double
 Dim Archivo As String
 Dim Rs As New ADODB.Recordset
    Descripcion = TxtFacDescripcion
    If Descripcion = "" Then Descripcion = "Factura de Mantenimiento"
    ObjHerramientas.SubCambiarCaracter FrmFacturas, "'", "´"
    'ObjHerramientas.SubCambiarCaracter FrmFacturas, ",", "."
    If Not IsNull(TxtManFecRecep) Then
        Sql = "UPDATE FACTURAS_MANTENIMIENTO SET " & _
              "FECHARECEPCION='" & TxtManFecRecep & "'," & _
              "MATRICULA='" & TxtMatricula & "'," & _
              "NUM_AUTORIZACION='" & TxtFacAutorizacion & "'," & _
              "FECHA='" & TxtFecFac & "'," & _
              "NUM_FACTURA='" & TxtFacNumero & "'," & _
              "DESCRIPCION='" & TxtFacDescripcion & "'," & _
              "IVA=" & Replace(CmbIva.List(CmbIva.ListIndex), ",", ".") & "," & _
              "BASE=" & Replace(TxtFacBase, ",", ".") & "," & _
              "IMPORTE_IVA=" & Replace(TxtFacIva, ",", ".") & "," & _
              "NIF='" & TxtNif & "'," & _
              "CRITERIOCAJA='" & txtCriterioCaja.text & "',"
              If ChkRecMan.Visible And ChkRecMan.value = 1 Then
                  Sql = Sql & "RECHAZADA='N',"
                 Cn.Execute "delete from facturas_rechazadas where idfactura=" & IdFacturaMantenimiento
               ElseIf ChkRecMan.Visible And ChkRecMan.value = 0 Then
                  Sql = Sql & "RECHAZADA='S',"
              ElseIf Rechazar = True Then
                 Sql = Sql & "RECHAZADA='S',"
              End If
        Sql = Sql & "TOTAL=" & Replace(TxtFacTotal, ",", ".") & _
              " WHERE IDFACTURA=" & IdFacturaMantenimiento
    Else
        Sql = ""
        Sql = "UPDATE FACTURAS_MANTENIMIENTO SET " & _
              "FECHARECEPCION=null ," & _
              "MATRICULA='" & TxtMatricula & "'," & _
              "NUM_AUTORIZACION='" & TxtFacAutorizacion & "'," & _
              "FECHA='" & TxtFecFac & "'," & _
              "NUM_FACTURA='" & TxtFacNumero & "'," & _
              "DESCRIPCION='" & TxtFacDescripcion & "'," & _
              "IVA=" & Replace(CmbIva.List(CmbIva.ListIndex), ",", ".") & "," & _
              "BASE=" & Replace(TxtFacBase, ",", ".") & "," & _
              "IMPORTE_IVA=" & Replace(TxtFacIva, ",", ".") & "," & _
              "NIF='" & TxtNif & "'," & _
              "CRITERIOCAJA='" & txtCriterioCaja.text & "',"
              If ChkRecMan.Visible And ChkRecMan.value = 1 Then
                  Sql = Sql & "RECHAZADA='N',"
                 Cn.Execute "delete from facturas_rechazadas where idfactura=" & IdFacturaMantenimiento
               ElseIf ChkRecMan.Visible And ChkRecMan.value = 0 Then
                  Sql = Sql & "RECHAZADA='S',"
              ElseIf Rechazar = True Then
                 Sql = Sql & "RECHAZADA='S',"
              End If
        Sql = Sql & "TOTAL=" & Replace(TxtFacTotal, ",", ".") & _
              " WHERE IDFACTURA=" & IdFacturaMantenimiento
    End If
    Cn.Execute Sql
    Rechazar = False
'    If TxtFacAutorizacion <> TxtDetAutorizacion Then
        Cn.Execute "update detalles_mantenimiento set NUM_AUTORIZACION='" & TxtFacAutorizacion & "' where idfactura=" & IdFacturaMantenimiento
'    End If
    If ChkRecMan.Visible And ChkRecMan.value = 1 Then
            Cn.Execute "update TIF set estado='T' where IDFACTURA=" & IdFacturaMantenimiento & " AND TIPOFACTURA='M'"
            Rs.Open "select * from tif where IDFACTURA=" & IdFacturaMantenimiento & " AND TIPOFACTURA='M' ", Cn, 3, 1
            Do While Not Rs.EOF
                Cn.Execute "update auxiliar" & IdUsuario & " set estado='T' where idfichero=" & Rs!IDFICHERO
                Rs.MoveNext
            Loop
            Rs.Close
    ElseIf ChkRecMan.Visible And ChkRecMan.value = 0 Then
            Cn.Execute "update TIF set estado='R' where IDFACTURA=" & IdFacturaMantenimiento & " AND TIPOFACTURA='M' "
            Rs.Open "select * from tif where IDFACTURA=" & IdFacturaMantenimiento & " AND TIPOFACTURA='M' ", Cn, 3, 1
            Do While Not Rs.EOF
                Cn.Execute "update auxiliar" & IdUsuario & " set estado='R' where idfichero=" & Rs!IDFICHERO
                Rs.MoveNext
            Loop
            Rs.Close
    ElseIf Rechazar = True Then
            Cn.Execute "update TIF set estado='R' where IDFACTURA=" & IdFacturaMantenimiento & " AND TIPOFACTURA='M' "
            Rs.Open "select * from tif where IDFACTURA=" & IdFacturaMantenimiento & " AND TIPOFACTURA='M' ", Cn, 3, 1
            Do While Not Rs.EOF
                Cn.Execute "update auxiliar" & IdUsuario & " set estado='R' where idfichero=" & Rs!IDFICHERO
                Rs.MoveNext
            Loop
            Rs.Close
    End If
Rechazar = False
End Sub

Private Sub CmdManAlta_Click()
 '*** Alta de Factura de Mantenimiento ***
'    Dim i As Integer
'    IdFacturaMantenimiento = -1
'    i = -1
'    Do While IdFacturaMantenimiento = -1
'        IdFacturaMantenimiento = ObjHerramientas.FunAutoNumerico("FACTURAS_MANTENIMIENTO")
'        If i > 50 Then
'            MsgBox "No se puede iniciar el Alta por concurrencia de Usuarios, inténtelo de nuevo", vbInformation, "No se puede iniciar el Alta"
'            Exit Sub
'        End If
'
'        i = i + 1
'    Loop
        'Tenemos un IdFactura válido, iniciamos el proceso de Alta
        'Vamos a ver si los ficheros son Tif
'         'joaquin
'        If File1.ListCount > 0 Then
'            If UCase(Right(File1.FileName, 3)) <> "TIF" Then
'            'Si no es TIF nos vamos
'            MsgBox "Los ficheros a tratar deben ser TIF, seleccione una carpeta con este tipo de Ficheros", vbInformation, "Ficheros no válidos"
'            Exit Sub
'        End If
'   End If
        TxtNif = ""
        FrmEmpresas.PrpTipoFactura = "M"
        LimpiarMantenimiento
        LimpiarDetMant
        FrmEmpresas.Show vbModal
        ModoEdicionMantenimiento
        TxtFecFac.SetFocus
        AccionMant = "Alta"
        IdFacturaMantenimiento = "-" & IdUsuario
        CargaGrdMantenimiento IdFacturaMantenimiento
End Sub

Private Function DameIdRuta() As Double
'*** Devolvemos el IdRuta de la tabla RUTAS correspondiente a la ruta actual ***
On Error Resume Next
 Dim Sql                As String
 Dim RsRuta             As ADODB.Recordset
 
    Sql = "SELECT IDRUTA FROM RUTAS WHERE RUTA='" & File1.Path & "'"
    Set RsRuta = New ADODB.Recordset
    RsRuta.Open Sql, Cn, adOpenStatic, adLockReadOnly
    DameIdRuta = RsRuta.Fields("IDRUTA")
    RsRuta.Close
    Set RsRuta = Nothing
End Function

Private Sub CmdManApartar_Click()
Dim RutaFactura             As String
Dim bo As BookmarkEnum
Dim Respuesta As Integer
Dim Rs As New ADODB.Recordset


Respuesta = MsgBox("La factura seleccionada pasará a estado Rechazado. ¿Desea rechazar la factura?", vbYesNo)

If Respuesta = 6 Then
    '*** Rechazamos una Factura ***
        If AccionMant = "Alta" Then
        Rs.Open "select count(*) from auxiliar" & IdUsuActivo & " where elige=-1", Cn, 3, 1
        If Rs(0) = 0 Then
            MsgBox ("No se puede grabar ninguna factura sin imagen asociada")
            Exit Sub
        End If
        Rs.Close
        End If
        Rechazar = True
        FrmApartar.TxtTipo = "M"
        FrmApartar.PrpIdFactura = IdFacturaMantenimiento
        RutaFactura = File1.Path
        If right(RutaFactura, 1) <> "\" Then RutaFactura = RutaFactura & "\"
        RutaFactura = RutaFactura & File1.filename
        FrmApartar.PrpRutaFactura = RutaFactura
        FrmApartar.Show vbModal
        If LoRechazo Then
            
            LimpiarMantenimiento
            LimpiarSiniestro
            LimpìarDetSiniestro
            ModoReposoSiniestro
            CmdSinAlta_Click
        Else
            Exit Sub
        End If
        ModoReposoMantenimiento
        CmdManAlta_Click
        ModoEdicionMantenimiento
        'ModoReposoMantenimiento
    Else
        Exit Sub
    End If
    

End Sub

Private Sub CmdManBaja_Click()
    If IdFacturaMantenimiento = -1 Then
        MsgBox "Para dar de baja una Factura debe tenerla cargada previamente", vbInformation, "No hay ninguna factura cargada"
    Else
     If MsgBox("¿Confirma la baja de la Factura: " & TxtFacDescripcion & "?", vbQuestion + vbYesNo, "Confirmación de Baja") = vbYes Then
        Eliminar = True
        CmdBorraTodo_Click
        BajaMantenimiento
        Cn.Execute "delete from detalles_mantenimiento where idfactura=" & IdFacturaMantenimiento
        LimpiarMantenimiento
        'AxView.Visualizar "Navegador", Trim(File1.Path & File1.FileName)
        OptTipo(0).value = True
        CmdBuscar_Click
        IdFacturaMantenimiento = -1
        lblpag1.Caption = ""
        lblpag3.Caption = ""
        LblMotivo.Visible = False
        Eliminar = False
     End If
    End If
End Sub
Private Sub BajaMantenimiento()
'*** Damos de baja la Factura presentada en la pantalla ***
 Dim Sql                As String
 Dim Rs As New ADODB.Recordset
 Dim Rs2 As New ADODB.Recordset
 Dim Pagina As Integer
 Dim Fich As String
 Dim Exten As String
 Dim Tabla As String
 Dim Ima As String
 Dim ID As Double
 
 Tabla = "VOL_MANTENIMIENTOS"
    Sql = "DELETE FROM DETALLES_MANTENIMIENTO WHERE IDFACTURA=" & IdFacturaMantenimiento
    Cn.Execute Sql
    Sql = "DELETE FROM FACTURAS_MANTENIMIENTO WHERE IDFACTURA=" & IdFacturaMantenimiento
    Cn.Execute Sql
        AdoFicheros.Refresh
        Rs.Open "select * from e_obje00 where idficha=" & IdFacturaMantenimiento, Cn, 3, 1
        Pagina = CInt(lblpag1)
        Do While Not Rs.EOF
            Ima = IDOC.ImagenObjeto(Tabla, IdFacturaMantenimiento, Pagina)
        
            Cn.Execute "UPDATE  TIF SET ESTADO='I' , idobj=0 WHERE idfactura=" & IdFacturaMantenimiento & " and tipofactura='M'"
            Rs2.Open "SELECT * FROM TIF WHERE IDFACTURA=" & IdFacturaMantenimiento & " and tipofactura='M'", Cn, 3, 1
                Do While Not Rs2.EOF
                    Cn.Execute "UPDATE  AUXILIAR" & IdUsuario & " SET ESTADO='I' , idobj=0 WHERE IDFICHERO=" & Rs2!IDFICHERO
                    Rs2.MoveNext
                Loop
            Rs2.Close
            AxView.Visualizar "visualizador", ""
            If Ima <> "" Then
                Kill Ima
            End If
            Ima = ""
            Pagina = Pagina + 1
            Rs.MoveNext
        Loop
        Rs.Close
        
        IDOC.BorrarUD "VOL_MANTENIMIENTOS", IdFacturaMantenimiento, -1, 1

        AdoFicheros.Refresh
        
        Dim R As New ADODB.Recordset
        
        R.Open "select max(id) from auxiliar" & IdUsuario & " where estado<>'I'", Cn, 3, 1
            On Error Resume Next
            AdoFicheros.Recordset.Move R(0), 0
        R.Close


End Sub

Private Sub CmdManCancelar_Click()
 Dim Sql                As String
    Select Case AccionMant
        Case "Alta"
               'Hay que eliminar de la BD las lineas de Detalle que pudieran existir
               Sql = "DELETE FROM DETALLES_MANTENIMIENTO WHERE IDFACTURA=" & IdFacturaMantenimiento
               Cn.Execute Sql
               LimpiarMantenimiento
               IdFacturaMantenimiento = -1
        Case "Modificacion"
            'Ponemos la informacion tal y como se encontraba antes de la Modifación
            ACajasMantenimiento
    End Select
    ModoReposoMantenimiento
End Sub

Private Sub CmdManModificar_Click()
'*** Modificamos una factura de mantenimiento ***
    If IdFacturaMantenimiento = -1 Or IdFacturaMantenimiento = "-" & IdUsuario Then
        MsgBox "Para modificar una Factura debe tenerla cargada previamente", vbInformation, "No hay ninguna factura cargada"
    Else
        AccionMant = "Modificar"
        ChkRecMan.Enabled = True
        ChkRecMan.value = 0
        ModoEdicionMantenimiento
        CmdDetBaja.Enabled = True
    End If
End Sub

Private Sub CmdMas_Click()
'*** Marcamos el Fichero como Rechazado (ESTADO='R') y pasamos al siguiente ***
 Dim Sql            As String
 Dim ListIndex      As Double

    If MsgBox("Si rechaza el fichero, no va a poder tratarlo más, ¿Desea Rechazarlo?", vbExclamation + vbYesNo, "Confirmacion de Rechazar Fichero") = vbYes Then
        IdRuta = DameIdRuta
        Sql = "UPDATE FICHEROS SET ESTADO='R' WHERE IDRUTA=" & IdRuta & " AND LISTINDEX=" & File1.ListIndex
        Cn.Execute Sql
        ListIndex = DameListIndex(IdRuta)
        File1.ListIndex = ListIndex
    End If
    
End Sub

Private Sub CmdOrigen_Click()

    If VerOrigen Then
        Fondo.Grid(gsColWidth, 0) = 0
        VerOrigen = False
    Else
        Fondo.Grid(gsColWidth, 0) = 3000
        VerOrigen = True
    End If
    
End Sub

Private Sub CmdRecuentoTif_Click(Index As Integer)
    ClaveF = Clavex
    FrmFicSinIndex.Show 1
End Sub

Private Sub CmdSalir_Click()
    
    If MsgBox("¿Desea salir de la aplicación?", vbQuestion + vbYesNo, "Confirmación de término de sesión") = vbYes Then
        Cn.Close
        Set Cn = Nothing
        Set ObjHerramientas = Nothing
        Terminar = True
        Unload Me
    End If

End Sub

Private Sub CmdSinApartar_Click()
Dim bo As Variant
Dim RutaFactura             As String
Dim Rs As New ADODB.Recordset
'*** Apartamos la factura por un motivo expreso ***
    LoRechazo = True
    FrmApartar.TxtTipo = "S"
    If AccionSin = "Alta" Then
        Rs.Open "select count(*) from auxiliar" & IdUsuActivo & " where elige=-1", Cn, 3, 1
        If Rs(0) = 0 Then
            MsgBox ("No se puede grabar ninguna factura sin imagen asociada")
            Exit Sub
        End If
        Rs.Close
    End If
    If AccionSin <> "Alta" Then
        Rechazar = True
        ModificacionSiniestro
        AdoFicheros.RecordSource = "select * from auxiliar" & IdUsuario & " order by nombrefichero"
        AdoFicheros.Refresh
            
    End If
    FrmApartar.PrpIdFactura = IdFacturaSiniestro
    RutaFactura = File1.Path
    If right(RutaFactura, 1) <> "\" Then RutaFactura = RutaFactura & "\"
    RutaFactura = RutaFactura & File1.filename
    FrmApartar.PrpRutaFactura = RutaFactura
    FrmApartar.Show vbModal
    If LoRechazo Then
        LimpiarSiniestro
        LimpìarDetSiniestro
        ModoReposoSiniestro
        CmdSinAlta_Click
    
    End If

End Sub

Private Sub CmdSustituirImagen_Click()
    Dim Rs As New ADODB.Recordset
    On Error Resume Next
    AdoFicheros.Recordset.MoveNext
    AdoFicheros.Recordset.MovePrevious
    On Error GoTo 0
    Rs.Open "select * from auxiliar" & IdUsuActivo & " where elige=-1", Cn, 3, 1
    If Rs.RecordCount > 1 Then
        MsgBox ("Ha de seleccionar unicamente 1 fichero")
    ElseIf Rs.RecordCount = 0 Then
        MsgBox ("No ha seleccionado el fichero que desea sustituir")
    ElseIf Rs.RecordCount = 1 Then
        IdFicheroSustituir = Rs!IDFICHERO
        AxView.Visualizar "Visualizador", ""
        FrmFich.Show
    End If
    Rs.Close
End Sub

Private Sub CmdVerConsulta_Click()
Dim Rs As New ADODB.Recordset
Dim Rs2 As New ADODB.Recordset
Dim Cuenta As Integer
Dim Ima As String
AccionSin = "Modificacion"
AccionMant = "Modificacion"

CmdSinAceptar.Enabled = False
CmdSinCancelar.Enabled = False
CmdSinApartar.Enabled = False
CmdSinAlta.Enabled = True
CmdSinBaja.Enabled = True
CmdSinModificar.Enabled = True
CmdDetSinAceptar.Enabled = False
CmdDetSinCancelar.Enabled = False
CmdDetSinAlta.Enabled = True
CmdDetSinBaja.Enabled = True
CmdDetSinModificar.Enabled = True
 
CmdManAceptar.Enabled = False
CmdManCancelar.Enabled = False
CmdManApartar.Enabled = False
CmdManAlta.Enabled = True
CmdManBaja.Enabled = True
CmdManModificar.Enabled = True
CmdDetAceptar.Enabled = False
CmdDetCancelar.Enabled = False
CmdDetAlta.Enabled = True
CmdDetBaja.Enabled = True
CmdDetModificacion.Enabled = True
 
 
 'On Error Resume Next
    LimpiarDetMant
    LimpìarDetSiniestro
    LimpiarMantenimiento
    LimpiarSiniestro
    Dim Tabla As String
    If OptTipo(0) Then
        'Factura de mantenimientos
        ACajasMantenimiento
        IdFacturaMantenimiento = AdoConsultas.Recordset.Fields("IDFACTURA")
        'ChkRecMan.Enabled = False
        'If AdoConsultas.Recordset.Fields("rechazada") = "N" Then
            Tabla = "VOL_MANTENIMIENTOS"
        IdFacturaSiniestro = -1
'        Rs.Open "SELECT * FROM TIF WHERE IDFACTURA=" & IdFacturaMantenimiento
'            Cn.Execute
'        Rs.Close
        On Error Resume Next
        Rs.Open "SELECT * FROM FACTURAS_MANTENIMIENTO WHERE IDFACTURA=" & IdFacturaMantenimiento, Cn, 3, 1
        If Rs!Rechazada = "N" Then
            ChkRecMan.Visible = False
            LblMotivo.Visible = False
        Else
        '    VOL = "VOL_RECHA_MANT"
            
'            Rs2.Open "select count(*) as cuenta from e_obje00 where idficha=" & IdFacturaMantenimiento & " and idtbl<>1 and idtbl<>2", Cn, 3, 1
'                Cuenta = Rs2!Cuenta
'            Rs2.Close
'            If Cuenta > 0 Then
'                Rs2.Open "select * from e_obje00 where idficha=" & IdFacturaMantenimiento & " and idtbl<>1 and idtbl<>2", Cn, 3, 1
'                If Rs2!idtbl = 4 Then
'                    Tabla = "VOL_RECHA_MANT"
'                ElseIf Rs2!idtbl = 3 Then
'                    Tabla = "VOL_RECHA_SIN"
'                ElseIf Rs2!idtbl = 2 Then
'                    Tabla = "VOL_SINIESTROS"
'                End If
'            Rs2.Close
'            End If
            ChkRecMan.Visible = True
            VerMotivo
        End If
        Rs.Close
'        AxView.Visualizar "Visualizador", IDOC.ImagenObjeto(Tabla, AdoConsultas.Recordset.Fields("IDFACTURA"), 1)
        'Dim Ima As String
'        Ima = IDOC.ImagenObjeto(Tabla, AdoConsultas.Recordset.Fields("IDFACTURA"), 1)
'        LblRuta.Caption = Ima
        TabFacturas.Tab = 0
    Else
        'Factura de Siniestros
        ACajasSiniestro
        IdFacturaSiniestro = AdoConsultas.Recordset.Fields("IDFACTURA")
        IdFacturaMantenimiento = -1
        Tabla = "VOL_SINIESTROS"
        
        'VOL = IIf(AdoConsultas.Recordset.Fields("rechazada") = "N", "VOL_SINIESTROS", "VOL_RECHA_SIN")
'        ChkRecupera.Visible = (AdoConsultas.Recordset.Fields("rechazada") = "S")
'        LblMotivo.Visible = ChkRecupera.Visible
'        VerMotivo
'        ChkRecupera.Enabled = False
        On Error Resume Next
        Rs.Open "SELECT * FROM FACTURAS_siniestro WHERE IDFACTURA=" & IdFacturaSiniestro, Cn, 3, 1
        If Rs!Rechazada = "N" Then
            ChkRecupera.Visible = False
            LblMotivo.Visible = False
        Else
            
'            Rs2.Open "select count(*) as cuenta from e_obje00 where idficha=" & IdFacturaSiniestro & " and idtbl<>1 and idtbl<>2", Cn, 3, 1
'                Cuenta = Rs2!Cuenta
'            Rs2.Close
'            If Cuenta > 0 Then
'                Rs2.Open "select *  from e_obje00 where idficha=" & IdFacturaSiniestro & " and idtbl<>1" 'and idtbl<>2"
'                If Rs2!idtbl = 4 Then
'                    Tabla = "VOL_RECHA_MANT"
'                ElseIf Rs2!idtbl = 3 Then
'                    Tabla = "VOL_RECHA_SIN"
'                ElseIf Rs2!idtbl = 2 Then
'                    Tabla = "VOL_SINIESTROS"
'                End If
'                Rs2.Close
'            End If
            ChkRecupera.Visible = True
            VerMotivo
        End If
        Rs.Close

'        Ima = IDOC.ImagenObjeto(Tabla, AdoConsultas.Recordset.Fields("IDFACTURA"), 1)
'        AxView.Visualizar "Visualizador", IDOC.ImagenObjeto(Tabla, AdoConsultas.Recordset.Fields("IDFACTURA"), 1)
'        Ima = IDOC.ImagenObjeto(Tabla, AdoConsultas.Recordset.Fields("IDFACTURA"), 1)
'        LblRuta.Caption = Ima

        TabFacturas.Tab = 1
    End If
    'lblpag3.Caption = IDOC.PaginasUD(Tabla, AdoConsultas.Recordset.Fields("IDFACTURA"))
    
    'lblpag1.Caption = 1
    'If CInt(lblpag3.Caption) > 0 Then
    '    lblpag1.Caption = "1"
    'Else
    '    lblpag1.Caption = "0"
    'End If

    CmdAgregarImagen.Enabled = True
    Frame4.Visible = True
End Sub
Private Sub VerMotivo()
Dim Rs As New ADODB.Recordset
Dim Sql As String

    Sql = "select m.descripcion from motivos as m,FACTURAS_RECHAZADAS as f where f.idfactura=" & AdoConsultas.Recordset.Fields("idfactura") & _
    " and m.idmotivo=f.idmotivo"
    Rs.Open Sql, Cn, 3, 1
    If Not Rs.EOF Then
        LblMotivo.Caption = Rs(0)
        LblMotivo.Visible = True
    Else
        LblMotivo.Visible = False
    End If
    Rs.Close
End Sub
Private Sub ACajasMantenimiento()
'*** Volcamos la informacion de una Factura de Mantenimiento ***
On Error Resume Next
Dim Sql                 As String
Dim Rs                  As ADODB.Recordset
Dim Aux                 As Variant

    Sql = "SELECT * FROM FACTURAS_MANTENIMIENTO WHERE IDFACTURA=" & AdoConsultas.Recordset.Fields("IDFACTURA")
    
    Set Rs = New ADODB.Recordset
    Rs.Open Sql, Cn, adOpenStatic, adLockReadOnly
    
    Aux = Rs.Fields("MATRICULA") & ""
    TxtMatricula = Aux
    Aux = Rs.Fields("FECHARECEPCION") & ""
    TxtManFecRecep = Aux
    
    Aux = Rs.Fields("NIF") & ""
    TxtNif = Aux
    Aux = Rs.Fields("FECHA") & ""
    TxtFecFac = Aux
    Aux = Rs.Fields("NUM_AUTORIZACION") & ""
    TxtFacAutorizacion = Aux
    Aux = Rs.Fields("NUM_FACTURA") & ""
    TxtFacNumero = Aux
    Aux = Rs.Fields("CRITERIOCAJA") & ""
    txtCriterioCaja = Aux
    Aux = Rs.Fields("BASE") & ""
    TxtFacBase = format((Aux), "###0.00")
    Aux = Rs.Fields("TOTAL") & ""
    TxtFacTotal = format((Aux), "###0.00")
    Aux = Rs.Fields("IVA") & ""
    ObjHerramientas.SubBuscaConValor CmbIva, CStr(Aux)
    Aux = Rs.Fields("IMPORTE_IVA") & ""
    TxtFacIva = format((Aux), "###0.00")
    Aux = Rs.Fields("DESCRIPCION") & ""
    TxtFacDescripcion = Aux
    Rs.Close
    Set Rs = Nothing
    LimpiarDetMant
    CargaGrdMantenimiento AdoConsultas.Recordset.Fields("IDFACTURA")
    ChkRecupera.value = 0
End Sub

Private Sub CmdVols_Click()
Dim Vols As scnVolumenesIDOC.scnVolumenes
   Set Vols = New scnVolumenesIDOC.scnVolumenes
   Vols.vCadenaConexion = CadenaConexion
 '  Vols.ConectarBD

   
   Vols.GestionVolumenes "Modal"
End Sub


Private Sub Command2_Click()
Dim Rs As New ADODB.Recordset
Dim IPag As Double
Dim I As Double
Dim Archivo As String

    Rs.Open "SELECT     e.IDFICHA FROM FACTURAS_SINIESTRO f INNER JOIN " & _
                      "E_OBJE00 e ON f.IDFACTURA = e.IDFICHA" & _
                      " WHERE     (f.RECHAZADA = 'S') AND (f.FECHA = '21/12/2006') AND (e.IDVOL = 2) AND (e.NPAG = 1) AND (e.IDTBL = 2)" & _
                      " ORDER BY f.FECHA", Cn, 3, 1
    Do Until Rs.EOF
              IDOC.BorrarUD "VOL_RECHA_SIN", Rs!IdFicha, 1, IPag
              IPag = IDOC.PaginasUD("VOL_SINIESTROS", Rs!IdFicha)
              For I = 1 To IPag
                Archivo = IDOC.ImagenObjeto("VOL_SINIESTROS", Rs!IdFicha, I)
                IDOC.IndexarIDOC "VOL_RECHA_SIN", Rs!IdFicha, 3, Archivo, "", ""
              Next
              IDOC.BorrarUD "VOL_SINIESTROS", Rs!IdFicha, 1, IPag
           Rs.MoveNext
    Loop
End Sub

Private Sub Command3_Click()
Dim Rs As New ADODB.Recordset
Dim Tabl As String
Dim Ruta As String
    
    Rs.Open "select * from facturas_siniestro", Cn, 3, 1
    Do Until Rs.EOF
        Tabl = IIf(Rs!Rechazada = "N", "VOL_SINIESTROS", "VOL_RECHA_SIN")
        Ruta = IDOC.ImagenObjeto(Tabl, Rs!IdFactura, 1)
        If Len(Ruta) > 0 Then
            If Len(Dir(Ruta)) = 0 Then
                Cn.Execute "INSERT INTO SINIMAGEN(IDFACTURA) VALUES (" & Rs!IdFactura & ")"
            End If
        Else
            Cn.Execute "INSERT INTO SINIMAGEN(IDFACTURA) VALUES (" & Rs!IdFactura & ")"
        End If
        Rs.MoveNext
    Loop
End Sub


Private Sub Command4_Click()
    frmLoginClave.Show 1
    CambioDirectorio = False
End Sub

Private Sub Command5_Click()
    Dim Ext As String
    Dim Tabla As String
    Dim Ima As String
    Dim I As Double
    If TabFacturas.Tab = 0 Then
            Tabla = "VOL_MANTENIMIENTOS"
        Else
            Tabla = "VOL_SINIESTROS"
    End If
    I = 1
    Do While Not I = CDbl(lblpag3.Caption) + 1
        Ima = IDOC.ImagenObjeto(Tabla, AdoConsultas.Recordset.Fields("IDFACTURA"), I)
        'Ext = Right(Ima, 3)
        'Ima = Mid(Ima, 1, (Len(Ima) - Len(Ext)))
        'Ima = Ima & "tif"
        Imagen1.ImageFileName = Ima
        Imagen1.PrintPages
    I = I + 1
    Loop

End Sub

Private Sub Dir1_Click()
   On Error Resume Next
   'File1.Path = Dir1.Path
   'CargaFicheros

End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
Frame4.Visible = False
'Con F12 guardamos y pasamos a la siguiente *******************************
    If KeyCode = 123 Then
        If TabFacturas.Tab = 0 Then
            'Estamos en Matenimiento, aceptamos e iniciamos un alta
            If Len(Trim(TxtNif.text)) > 0 Then
                CmdManAceptar_Click
                If CmdManAlta.Enabled Then CmdManAlta_Click
            End If
        Else
         'Estamos en Siniestro, aceptamos e iniciamos un alta
          If Not CmdSinAceptar.Enabled Then
            If CmdDetSinAceptar.Enabled Then
               'Estamos en siniestros, aceptamos la linea de detalle
               CmdDetSinAceptar.SetFocus
               CmdDetSinAceptar_Click
            End If
          End If
          If CmdDetSinAlta.Enabled Then
            CmdSinAceptar_Click
            If Error = True Then Exit Sub
            If CmdSinAlta.Enabled Then CmdSinAlta_Click
          End If
        End If
    End If
    
'Con F9 guardamos las lineas de detalle *************************************
    If KeyCode = 120 Then
        If TabFacturas.TabEnabled(0) = True Then
         'Estamos en Matenimiento, aceptamos la linea de detalle
         CmdDetAceptar_Click
        Else
         If CmdDetSinAceptar.Enabled Then
            'Estamos en siniestros, aceptamos la linea de detalle
            CmdDetSinAceptar.SetFocus
            CmdDetSinAceptar_Click
         End If
        End If
    End If
    
'Con F10 iniciamos una nueva linea ******************************************
    If KeyCode = 121 Then
        If TabFacturas.TabEnabled(0) = True Then
         'Estamos en Matenimiento, iniciamos una nueva linea de detalle
         CmdDetAlta_Click
        Else
         'Estamos en Matenimiento, iniciamos una nueva linea de detalle
         CmdDetSinAlta_Click
        End If
    End If
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
Select Case KeyCode
    Case 113
    FraCondEco.Visible = True
End Select

End Sub

Private Sub Form_Load()
 Dim Di             As String
 Dim Rs As ADODB.Recordset
 Dim locid As String
 Dim Ruta As String
 Set Cn = New ADODB.Connection
 Set Rs = New ADODB.Recordset
    'Abrimos la conexión
    CambioDirectorio = False
    VerVersionexe
    NoCambia = True
    
    'Cn.ConnectionString = "Provider=SQLOLEDB.1;Password=scnsis;Persist Security Info=True;User ID=usuarioscn;Initial Catalog=ISOGES2;Data Source=srvscnsis"
    Cn.ConnectionString = "dsn=isoges2;Pwd=Scn*28860;User ID=usuarioscn"

    Cn.Open
    FrmLogin.Show 1
     If LogOk = False Then
        End
    End If
   Dim I As Double
    
    Cn.Close
    
    
    frmLoginClave.Show 1
    If frmLoginClave.LoginSucceeded = False Then
        End
    End If
    Unload frmLoginClave
    
        
CadenaConexion = "dsn=FacturasAld;User ID=usuarioscn;pwd=Scn*28860"


    Cn.ConnectionString = CadenaConexion
    Cn.Open
    'Inicializamos el objeto de Herramientas
    Set ObjHerramientas = New Herramientas.ClsHerramientas
    ObjHerramientas.PrpCn = CadenaConexion
    locid = Winsock1.LocalIP
    locid = "150" & Mid(locid, InStrRev(locid, ".") + 1)
    IdUsuario = IdUsuActivo
    
    Dim Cuenta As Double
    'Rs.Open "SELECT COUNT(*) FROM ULTIMODIRECTORIO WHERE IDUSUARIO=" & IdUsuario, Cn, 3, 1
    '    Cuenta = Rs(0)
    'Rs.Close
    'If Cuenta > 0 Then
    '    Rs.Open "SELECT * FROM ULTIMODIRECTORIO WHERE IDUSUARIO=" & IdUsuario
    '        Drive1.Drive = Left(Rs!directorio, 3)
    '        Dir1.Path = Rs!directorio
    '    Rs.Close
    'Else
        'Ruta = "Q:\PROYECTOS\0362_ALD_FACTURAS_SINIESTROS_INDEX"
        
        Rs.Open "SELECT * FROM usuarios_ruta WHERE IDUSUARIO=" & IdUsuario, Cn, 3, 1
        If Not Rs.EOF Then
            Drive1.Drive = left(Rs!Ruta, 3)
            Dir1.Path = Rs!Ruta
        Else
            Ruta = App.Path
            Drive1.Drive = left(Ruta, 3)
            Dir1.Path = Ruta
        
        End If
        
        Rs.Close

    'End If
    CmdHerramientas.Visible = True ' (IdUsuActivo = 14 Or IdUsuActivo = 26 Or IdUsuActivo = 139 Or IdUsuActivo = 233 Or IdUsuActivo = 148 Or IdUsuActivo = 182 Or IdUsuActivo = 228)
    CmdExportar.Visible = True ' (IdUsuActivo = 14 Or IdUsuActivo = 26 Or IdUsuActivo = 139 Or IdUsuActivo = 233 Or IdUsuActivo = 148 Or IdUsuActivo = 182 Or IdUsuActivo = 228)
    CmdExportar.Enabled = True ' (IdUsuActivo = 14 Or IdUsuActivo = 26 Or IdUsuActivo = 139 Or IdUsuActivo = 233 Or IdUsuActivo = 148 Or IdUsuActivo = 182 Or IdUsuActivo = 228)
'rrd:
'    End If
    On Error GoTo 0
    'Cargamos las imágenes del interfaz
    CmdManAlta.Picture = Img16.ListImages("Alta").Picture
    CmdHerramientas.Picture = Img16.ListImages("llave").Picture
    CmdManBaja.Picture = Img16.ListImages("Baja").Picture
    CmdManModificar.Picture = Img16.ListImages("Modificar").Picture
    CmdManAceptar.Picture = Img16.ListImages("Aceptar").Picture
    CmdManCancelar.Picture = Img16.ListImages("Cancelar").Picture
    CmdManApartar.Picture = Img16.ListImages("Apartar").Picture
    CmdDesglose.Picture = Img16.ListImages("Maestro").Picture
    CmdSinAlta.Picture = Img16.ListImages("Alta").Picture
    CmdSinBaja.Picture = Img16.ListImages("Baja").Picture
    CmdSinModificar.Picture = Img16.ListImages("Modificar").Picture
    CmdSinAceptar.Picture = Img16.ListImages("Aceptar").Picture
    CmdSinCancelar.Picture = Img16.ListImages("Cancelar").Picture
    CmdSinApartar.Picture = Img16.ListImages("Apartar").Picture
    CmdExportar.Picture = Img16.ListImages("Exportar").Picture
    CmdOrigen.Picture = Img16.ListImages("Carpeta").Picture
    CmdSalir.Picture = Img16.ListImages("Salir").Picture
    CmdDetAlta.Picture = Img16.ListImages("Alta").Picture
    CmdDetBaja.Picture = Img16.ListImages("Baja").Picture
    CmdDetModificacion.Picture = Img16.ListImages("Modificar").Picture
    CmdDetAceptar.Picture = Img16.ListImages("Aceptar").Picture
    CmdDetCancelar.Picture = Img16.ListImages("Cancelar").Picture
    CmdDetSinAlta.Picture = Img16.ListImages("Alta").Picture
    CmdDetSinBaja.Picture = Img16.ListImages("Baja").Picture
    CmdDetSinModificar.Picture = Img16.ListImages("Modificar").Picture
    CmdDetSinAceptar.Picture = Img16.ListImages("Aceptar").Picture
    CmdDetSinCancelar.Picture = Img16.ListImages("Cancelar").Picture
    CmdMas.Picture = Img16.ListImages("Prohibido").Picture
    Set Rs = New ADODB.Recordset
    Rs.Open "SELECT * FROM IVA ORDER BY VALOR", Cn, 3, 1
    'On Error GoTo rrd
    CmbIva.Clear
    CmbSinIva.Clear
    Dim II As Integer
    II = 0
    Do Until Rs.EOF
    'Cargamos el CmbIva y por defecto mostramos el 16%
        CmbIva.AddItem Rs!Valor, II
        CmbSinIva.AddItem Rs!Valor, II
        II = II + 1
        Rs.MoveNext
    Loop
    CmbIva.ListIndex = II - 1
    CmbSinIva.ListIndex = II - 1
    Rs.Close
    '*** Cargamos el AxIdoc ****
    IDOC.CadenaConexion = CadenaConexion
    IDOC.CargarVolumenes
    
    'Inicializamos la variable "VerOrigen" a True pq por defecto se muestra
    VerOrigen = True
    
    GrdFicheros.FetchRowStyle = True
    
    'Iniciamos en Modo Reposo
    ModoReposoMantenimiento
    
    'Cargamos los orifgenes de los Grids
    AdoMantenimiento.ConnectionString = CadenaConexion
    AdoConsultas.ConnectionString = CadenaConexion
    AdoSiniestros.ConnectionString = CadenaConexion
    
    'Establecemos forma de los Grid
    GrdMantenimiento.Columns(0).width = 920
    GrdMantenimiento.Columns(1).width = 620
    GrdMantenimiento.Columns(2).width = 2100
    GrdMantenimiento.Columns(3).width = 720
    
    GrdSiniestro.Columns(0).width = 700
    GrdSiniestro.Columns(1).width = 700
    GrdSiniestro.Columns(2).width = 500
    GrdSiniestro.Columns(3).width = 700
    GrdSiniestro.Columns(4).width = 500
    GrdSiniestro.Columns(5).width = 700
    GrdSiniestro.Columns(6).width = 700
    GrdSiniestro.Columns(7).width = 700
    GrdSiniestro.Columns(8).width = 700
    GrdSiniestro.Columns(9).width = 700
    
    'Establecemos dimensiones del Grid de Consultas
    GrdConsultas.Columns(0).width = 1200
    GrdConsultas.Columns(1).width = 1200
    GrdConsultas.Columns(2).width = 1200
    GrdConsultas.Columns(3).width = 1200
    GrdConsultas.Columns(0).Fix True, 0
    GrdConsultas.Columns(1).Fix True, 1
    GrdConsultas.FetchRowStyle = True
    AdoFicheros.ConnectionString = CadenaConexion

    'AdoFicheros.RecordSource = "SELECT * FROM AUXILIAR  WHERE IDUSUARIO=-1962"
    AdoFicheros.RecordSource = "SELECT * FROM AUXILIAR" & IdUsuario
    AdoFicheros.Refresh
    'Inicalizamos los identificadores de Facturas
    IdFacturaMantenimiento = -1
    IdFacturaSiniestro = -1
    'CargaFicheros
    HabilitaSiniestro False
    LblMotivo.Visible = False
    TabAnt = 1
    TabFacturas.Tab = 1
End Sub

Private Sub Dir1_Change()

'   Dim Rs As New ADODB.Recordset
'   Dim Anterior As String
'   On Error Resume Next
'    CargaFicheros
'
'   File1.Path = Dir1.Path
'
   If CambioDirectorio Then
        MsgBox "Si cambia de directorio no debería cambiar su clave?????"
   End If

    MousePointer = vbHourglass
    CargaFicheros

'    On Error Resume Next
    AdoFicheros.RecordSource = "select * from auxiliar" & IdUsuario & "  order by NOMBREFICHERO"
    AdoFicheros.Refresh
    
    Dim R As New ADODB.Recordset
    AdoFicheros.Refresh
    R.Open "select max(id) from auxiliar" & IdUsuario & " where estado<>'I'", Cn, 3, 1
        On Error Resume Next
        AdoFicheros.Recordset.Move R(0), 0
    R.Close
Dim reg As Integer

    Cn.Execute "update usuarios_ruta set ruta='" & Dir1.Path & "' where idusuario=" & IdUsuActivo, reg
    If reg < 1 Then
        Cn.Execute "insert into usuarios_ruta (ruta,idusuario)values('" & Dir1.Path & "'," & IdUsuActivo & ")"
    End If
    MousePointer = Default
End Sub
Private Sub CargaFicheros()
 Dim Camino             As String
 Dim Sql                As String
 Dim Rsficheros         As ADODB.Recordset
 Dim Rs                 As New ADODB.Recordset
 Dim ListIndex          As Double
 Dim I                  As Integer
 Dim j As Integer
 Dim H As String
 Dim Rs2 As New ADODB.Recordset
 Dim Obj As Double
 Dim Cuenta As Integer
 Dim Estado As String
    'On Error Resume Next
    Dim Fichero As String
    Dim RutaOrigen As String
    Dim IdObj As Double
    On Error Resume Next
    Cn.Execute "drop table auxFICH" & IdUsuActivo
    RutaOrigen = Dir1.Path
    If right(RutaOrigen, 1) = "\" Then
        RutaOrigen = RutaOrigen
    Else
        RutaOrigen = RutaOrigen & "\"
    End If
    Fichero = Dir(RutaOrigen & "*.tif")
    Estado = "I"
    Cn.Execute "CREATE TABLE [dbo].[AUXFICH" & IdUsuario & "] (" & _
                   " [Id] [numeric](18, 0) IDENTITY (1, 1) NOT NULL ," & _
                   " [IdObj] [float]  NULL ," & _
                   " [NOMBREFICHERO] [varchar] (50) COLLATE Modern_Spanish_CI_AS NULL ," & _
                   " [RUTAORIGEN] [varchar] (300) COLLATE Modern_Spanish_CI_AS NULL ," & _
                   " [ESTADO] [varchar] (1) COLLATE Modern_Spanish_CI_AS NULL)"

    Do While Len(Fichero) > 0
      Cn.Execute "insert into auxFICH" & IdUsuActivo & " (NOMBREFICHERO,RUTAORIGEN,ESTADO) values ('" & Fichero & "','" & RutaOrigen & "','I')"
        Fichero = Dir
    Loop
    Sql = "INSERT INTO TIF([NOMBREFICHERO], [RUTAORIGEN], [ESTADO])" & _
            " SELECT DISTINCT A.NOMBREFICHERO, A.RUTAORIGEN, 'I'" & _
            " FROM AUXFICH" & IdUsuario & " A" & _
            " LEFT JOIN TIF ON ISNULL(TIF.NOMBREFICHERO,'')= ISNULL(A.NOMBREFICHERO,'')" & _
            " AND ISNULL(TIF.RUTAORIGEN,'')= ISNULL(A.RUTAORIGEN,'')" & _
            " Where Tif.IDFICHERO Is Null"
    Cn.Execute Sql
    On Error Resume Next
    Cn.Execute "drop table AUXILIAR" & IdUsuario
    Cn.Execute "CREATE TABLE [dbo].[AUXILIAR" & IdUsuario & "] (" & _
                       " [Id] [numeric](18, 0) IDENTITY (1, 1) NOT NULL ," & _
                       " [IdFichero] [numeric] NOT NULL ," & _
                       " [IdObj] [float]  NULL ," & _
                       " [NPAG] [float]  NULL ," & _
                       " [elige] [int] NOT NULL ," & _
                       " [NOMBREFICHERO] [varchar] (50) COLLATE Modern_Spanish_CI_AS NULL ," & _
                       " [RUTAORIGEN] [varchar] (300) COLLATE Modern_Spanish_CI_AS NULL ," & _
                       " [ESTADO] [varchar] (1) COLLATE Modern_Spanish_CI_AS NULL)"
    Rs.Open "SELECT * FROM TIF WHERE RUTAORIGEN='" & RutaOrigen & "' ORDER BY NOMBREFICHERO", Cn, 3, 1
    Do While Not Rs.EOF
        If IsNull(Rs!IdObj) Then
            IdObj = 0
        End If
        Cn.Execute "INSERT INTO AUXILIAR" & IdUsuario & "(ELIGE,IDFICHERO,NOMBREFICHERO,RUTAORIGEN,ESTADO,IDOBJ) VALUES (0," & _
                            Rs!IDFICHERO & ",'" & Rs!NOMBREFICHERO & " ','" & Rs!RutaOrigen & "','" & Rs!Estado & "'," & IdObj & ")"
        Rs.MoveNext
    Loop
    Rs.Close
    AdoFicheros.ConnectionString = CadenaConexion
    AdoFicheros.RecordSource = "SELECT * FROM AUXILIAR" & IdUsuario & " ORDER BY NOMBREFICHERO"
    AdoFicheros.Refresh
End Sub
Private Sub Drive1_Change()
   On Error Resume Next
   If NoCambia Then
   Dir1.Path = Drive1.Drive
   End If
End Sub

Private Sub File1_Click()
 Dim Camino             As String
 Dim Sql                As String
 Dim Rsficheros         As ADODB.Recordset
 Dim ListIndex          As Double
 
   'On Error Resume Next
   'joaquin
'   If UCase(Right(File1.FileName, 3)) <> "TIF" Then
'        'Si no es TIF nos vamos
'        MsgBox "Los ficheros a tratar deben ser TIF, seleccione una carpeta con este tipo de Ficheros", vbInformation, "Ficheros no válidos"
'        Exit Sub
'   End If
   Camino = File1.Path
   If right(Camino, 1) <> "\" Then Camino = Camino & "\"
   '*** Hay que ir al útimo fichero tratado en la carga de Facturas ***
   
   '1.- Si la ruta es nueva la registramos
    Sql = "SELECT * FROM RUTAS WHERE RUTA='" & File1.Path & "'"
    Set Rsficheros = New ADODB.Recordset
    Rsficheros.Open Sql, Cn, adOpenStatic, adLockReadOnly
    If Rsficheros.EOF Then RegistraFicheros
    
    'Cerramos el Recordset y liberamos la memoria que ocupaba
    Rsficheros.Close
    Set Rsficheros = Nothing
   '2.- Buscamos el primer fichero a tratar (funcion DameListIndex) y lo seleccionamos automáticamente
    
    ListIndex = DameListIndex(IdRuta)
    If ListIndex <> -1 Then
        'Visualizamos el fichero a tratar
        File1.ListIndex = ListIndex
        Camino = Camino & File1.filename
        AxView.Visualizar "Visualizador", Camino
    Else
        'No quedan Ficheros a Tratar en la Carpeta
        MsgBox "Todos los ficheros de esta carpeta han sido o estan siendo tratados y no queda ninguno por tratar", vbInformation, "No quedan Ficheros a tratar"
    End If
    
End Sub

Private Sub IndexarFactura(Optional Rechazada As Boolean = False)
'*** Vamos a Indexar la factura en su volumen correspondiente ***
Dim Ruta                As String
Dim Rs As ADODB.Recordset
Dim Rs2 As New ADODB.Recordset
Dim RsIdObj As New ADODB.Recordset
Dim IdObj As Double
Dim bo As Variant
Dim Fichero As Integer
Dim Fich As String
Dim Cuenta As Integer
Dim TipoFactura As String
Dim I As Integer
Dim FicheroExiste As String
Dim X
Dim R As New ADODB.Recordset
Dim Sql As String
'    'On Error Resume Next
'    If Not AdoFicheros.Recordset.EOF Then
'        Set Rs = AdoFicheros.Recordset.Clone
'        Rs.Filter = "ELIGE<>0"
'        If Rs.RecordCount > 0 Then
'            I = 1
'            Do Until Rs.EOF
'                Ruta = Dir1.Path
'                If right(Ruta, 1) <> "\" Then Ruta = Ruta & "\"
'                Ruta = Ruta & Rs("nombreFICHERO")
'                Fichero = Rs!ID
'                Select Case TabFacturas.Tab
'                    Case 0
'                        'Indexar Factura de Mantenimiento
'                        IDOC.IndexarIDOC ("VOL_MANTENIMIENTOS"), IdFacturaMantenimiento, IDOC.IdVOlumenIDOC("VOL_MANTENIMIENTOS"), Ruta, Fichero, Time
'                        RsIdObj.Open "select max(idobj) from e_obje00 where comentario='" & Fichero & "'", Cn, 3, 1
'                            IdObj = RsIdObj(0)
'                        RsIdObj.Close
'                        IdFactura = IdFacturaMantenimiento
'                        TipoFactura = "M"
'                        FicheroExiste = IDOC.ImagenObjeto("VOL_MANTENIMIENTO", IdFacturaMantenimiento, I)
'                        If (Dir(FicheroExiste)) = "" Then
'                            MsgBox "El fichero no se ha indexado correctamente, por favor compruebe la exitencia del siguiente fichero " & FicheroExiste
'                        End If
'
'                    Case 1
'                        'IDOC.IndexarIDOC ("VOL_SINIESTROS"), IdFacturaSiniestro, IDOC.IdVOlumenIDOC("VOL_SINIESTROS"), Ruta, Fichero, Time
'                        IDOC.IndexarIDOC ("VOL_SINIESTROS"), IdFacturaSiniestro, IDOC.IdVOlumenIDOC("VOL_MANTENIMIENTOS"), Ruta, Fichero, Time
'                        RsIdObj.Open "select max(idobj) from e_obje00 where comentario='" & Fichero & "'", Cn, 3, 1
'                            IdObj = RsIdObj(0)
'                        RsIdObj.Close
'                        IdFactura = IdFacturaSiniestro
'                        TipoFactura = "S"
'                        FicheroExiste = IDOC.ImagenObjeto("VOL_SINIESTROS", IdFacturaSiniestro, I)
'                        If (Dir(FicheroExiste)) = "" Then
'                            MsgBox "El fichero no se ha indexado correctamente, por favor compruebe la exitencia del siguiente fichero " & FicheroExiste
'                        End If
'                End Select
'                Cn.Execute "update auxiliar" & IdUsuario & " set estado='T' ,idobj=" & IdObj & " where ID=" & Rs!ID
'                Rs2.Open "select * from auxiliar" & IdUsuario & " where  ID=" & Rs!ID, Cn, 3, 1
'                If Not Rs2.EOF Then
'                    Dim Sql As String
'                    Cn.Execute "update TIF set estado='T', idobj=" & IdObj & ",IDUSUARIO=" & IdUsuario & ", IDFACTURA=" & IdFactura & ",TIPOFACTURA='" & TipoFactura & "',FECHA='" & Date & "' where IDFICHERO=" & Rs!IDFICHERO
'                End If
'                Rs2.Close
'
'                Rs.MoveNext
'                I = I + 1
'            Loop
'            Cn.Execute "update auxiliar" & IdUsuario & " set elige=0"
''##################################################################################################################
''                                                                   CONTROL SOLAPAMIENTO IMAGENES
''##################################################################################################################
'
'            Rs2.Open "SELECT * FROM E_OBJE00 WHERE IDOBJ=" & IdObj & " AND COMENTARIO='" & Fichero & "'", Cn, 3, 1
'                Fich = Rs2!IdFicher
'            Rs2.Close
'            Rs2.Open "SELECT     COUNT(*) AS cuenta, IDVOL, IDFICHER, EXTEN From E_OBJE00 WHERE     (IDFICHER = '" & Fich & "') GROUP BY IDVOL, IDFICHER, EXTEN", Cn, 3, 1
'            Do While Not Rs2.EOF
'                Cuenta = Rs2!Cuenta
'                If Cuenta > 1 Then
'                    MsgBox "Revisar Imagen indexada!!!", vbExclamation
'                    Exit Sub
'                End If
'            Rs2.MoveNext
'            Loop
'            Rs2.Close
''##################################################################################################################
''                                                                   FIN CONTROL SOLAPAMIENTO IMAGENES
''##################################################################################################################
'
'
'        Else
'            I = 1
'            Ruta = Dir1.Path
'            If right(Ruta, 1) <> "\" Then Ruta = Ruta & "\"
'            Ruta = Ruta & AdoFicheros.Recordset.Fields("nombreFICHERO")
'            Fichero = Rs!ID
'            Select Case TabFacturas.Tab
'                Case 0
'                       IDOC.IndexarIDOC ("VOL_MANTENIMIENTOS"), IdFacturaMantenimiento, IDOC.IdVOlumenIDOC("VOL_MANTENIMIENTOS"), Ruta, Fichero, Time
'                        RsIdObj.Open "select max(idobj) from e_obje00 WHERE comentario='" & Fichero & "'", Cn, 3, 1
'                            IdObj = RsIdObj(0)
'                        RsIdObj.Close
'                        FicheroExiste = IDOC.ImagenObjeto("VOL_MANTENIMIENTOS", IdFacturaMantenimiento, I)
'                        If (Dir(FicheroExiste)) = "" Then
'                            MsgBox "El fichero no se ha indexado correctamente, por favor compruebe la exitencia del siguiente fichero " & FicheroExiste
'                        End If
'
'                    Case 1
'                        'IDOC.IndexarIDOC ("VOL_SINIESTROS"), IdFacturaMantenimiento, IDOC.IdVOlumenIDOC("VOL_SINIESTROS"), Ruta, Fichero, Time
'                        IDOC.IndexarIDOC ("VOL_SINIESTROS"), IdFacturaSiniestro, IDOC.IdVOlumenIDOC("VOL_MANTENIMIENTOS"), Ruta, Fichero, Time
'                        RsIdObj.Open "select max(idobj) from e_obje00 WHERE comentario='" & Fichero & "'", Cn, 3, 1
'                            IdObj = RsIdObj(0)
'                        RsIdObj.Close
'                        FicheroExiste = IDOC.ImagenObjeto("VOL_SINIESTROS", IdFacturaSiniestro, I)
'                        If (Dir(FicheroExiste)) = "" Then
'                            MsgBox "El fichero no se ha indexado correctamente, por favor compruebe la exitencia del siguiente fichero " & FicheroExiste
'                        End If
'
'            End Select
'                Cn.Execute "update auxiliar" & IdUsuario & " set estado='T' , idobj=" & IdObj & "  where ID=" & Fichero
'                Cn.Execute "update auxiliar" & IdUsuario & " set elige=0 "
'
'                '##################################################################################################################
'                '                                                                   CONTROL SOLAPAMIENTO IMAGENES
'                '##################################################################################################################
'
'                    Rs2.Open "SELECT * FROM E_OBJE00 WHERE IDOBJ=" & IdObj & " AND COMENTARIO='" & IdRuta & Fichero, ""
'                        Fich = Rs2!IdFicher
'                    Rs2.Close
'                    Rs2.Open "SELECT     COUNT(*) AS cuenta, IDVOL, IDFICHER, EXTEN From E_OBJE00 WHERE     (IDFICHER = '" & Fich & "') GROUP BY IDVOL, IDFICHER, EXTEN", Cn, 3, 1
'                    Do While Not Rs2.EOF
'                        Cuenta = Rs2!Cuenta
'                        If Cuenta > 1 Then
'                            MsgBox "Revisar Imagen indexada!!!", vbExclamation
'                            Exit Sub
'                        End If
'                    Rs2.MoveNext
'                    Loop
'                    Rs2.Close
'                '##################################################################################################################
'                '                                                                   FIN CONTROL SOLAPAMIENTO IMAGENES
'                '##################################################################################################################
'
'        End If
'        Rs.Close
'        Set Rs = Nothing
        
    If Not AdoFicheros.Recordset.EOF Then
       
        Select Case TabFacturas.Tab
            Case 0
                TipoFactura = "M"
                IdFactura = IdFacturaMantenimiento
            Case 1
                TipoFactura = "S"
                IdFactura = IdFacturaSiniestro
        End Select
        
        Set Rs = AdoFicheros.Recordset.Clone
        Rs.Filter = "ELIGE<>0"
        If Rs.RecordCount > 0 Then
            I = 0
            Do Until Rs.EOF
                I = I + 1
                Sql = "update tif set estado='T',IDUSUARIO=" & IdUsuActivo & ",IDFACTURA=" & IdFactura & ",FECHA= GETDATE(),NPAG=" & I & ",TIPOFACTURA='" & TipoFactura & "',IDOC='N' WHERE IDFICHERO=" & Rs!IDFICHERO
                Cn.Execute Sql
                Sql = "update AUXILIAR" & IdUsuActivo & " set estado='T',NPAG=" & I & " WHERE IDFICHERO=" & Rs!IDFICHERO
                Cn.Execute Sql
                Rs.MoveNext
            Loop
        End If
        Cn.Execute "UPDATE AUXILIAR" & IdUsuActivo & " SET ELIGE=0"
        AdoFicheros.Refresh
        Sql = "select max(id) from auxiliar" & IdUsuario & " where estado<>'I'"
        R.Open "select max(id) from auxiliar" & IdUsuario & " where estado<>'I'", Cn, 3, 1
            AdoFicheros.Recordset.Move R(0), 0
        R.Close
        IdFactura = -1
    End If
End Sub

'Private Sub IndexarFacturaMod()
''*** Vamos a Indexar la factura en su volumen correspondiente ***
'Dim Ruta                As String
'Dim Rs As ADODB.Recordset
'Dim Rs2 As New ADODB.Recordset
'Dim bo As Variant
'Dim Fichero As String
'Dim IdObj As Double
'Dim TipoFactura As String
'Dim I As Double
'Dim FicheroExiste As String
'    If Not AdoFicheros.Recordset.EOF Then
'        Set Rs = AdoFicheros.Recordset.Clone
'        Rs.Filter = "ELIGE<>0 and ESTADO='I'"
'        If Rs.RecordCount > 0 Then
'            Do Until Rs.EOF
'                Ruta = Dir1.Path
'                If right(Ruta, 1) <> "\" Then Ruta = Ruta & "\"
'                Ruta = Ruta & Rs("nombreFICHERO")
'                Fichero = Rs!nombrefichero
'                Select Case TabFacturas.Tab
'                    Case 0
'                        'Indexar Factura de Mantenimiento
'                        IDOC.IndexarIDOC "VOL_MANTENIMIENTOS", IdFacturaMantenimiento, IDOC.IdVOlumenIDOC("VOL_MANTENIMIENTOS"), Ruta, Fichero, Time
'                        IdFactura = IdFacturaMantenimiento
'                        FicheroExiste = IDOC.ImagenObjeto("VOL_MANTENIMIENTOS", IdFacturaMantenimiento, I)
'                        If (Dir(FicheroExiste)) = "" Then
'                            MsgBox "El fichero no se ha indexado correctamente, por favor compruebe la exitencia del siguiente fichero " & FicheroExiste
'                        End If
'
'                    Case 1
'                        'Indexar Factura de Siniestro
'                        'IDOC.IndexarIDOC "VOL_SINIESTROS", IdFacturaSiniestro, IDOC.IdVOlumenIDOC("VOL_SINIESTROS"), Ruta, "", ""
'                        IDOC.IndexarIDOC "VOL_SINIESTROS", IdFacturaSiniestro, IDOC.IdVOlumenIDOC("VOL_MANTENIMIENTOS"), Ruta, Fichero, Time
'                        IdFactura = IdFacturaSiniestro
'                        FicheroExiste = IDOC.ImagenObjeto("VOL_SINIESTROS", IdFacturaSiniestro, I)
'                        If (Dir(FicheroExiste)) = "" Then
'                            MsgBox "El fichero no se ha indexado correctamente, por favor compruebe la exitencia del siguiente fichero " & FicheroExiste
'                        End If
'
'                End Select
'
'                Cn.Execute "update auxiliar" & IdUsuario & " set estado='T' ,idobj=" & IdObj & " where ID=" & Rs!ID
'                Rs2.Open "select * from auxiliar" & IdUsuario & " where  ID=" & Rs!ID, Cn, 3, 1
'                If Not Rs2.EOF Then
'                    Dim Sql As String
'                    Cn.Execute "update TIF set estado='T', idobj=" & IdObj & ",IDUSUARIO=" & IdUsuario & ", IDFACTURA=" & IdFactura & ",TIPOFACTURA='" & TipoFactura & "',FECHA='" & Date & "' where IDFICHERO=" & Rs!IDFICHERO
'                End If
'                Rs2.Close
'                Rs.MoveNext
'            Loop
'            Cn.Execute "update auxiliar set elige=0 AND IDUSUARIO=" & IdUsuario
'        Else
'            If AdoFicheros.Recordset.Fields("ESTADO") = "I" Then
'                Ruta = Dir1.Path
'                If right(Ruta, 1) <> "\" Then Ruta = Ruta & "\"
'                Ruta = Ruta & AdoFicheros.Recordset.Fields("nombreFICHERO")
'                Fichero = Rs!ID
'                Select Case TabFacturas.Tab
'                    Case 0
'                        'Indexar Factura de Mantenimiento
'                        IDOC.IndexarIDOC "VOL_MANTENIMIENTOS", IdFacturaMantenimiento, IDOC.IdVOlumenIDOC("VOL_MANTENIMIENTOS"), Ruta, Fichero, Time
'                        IdFactura = IdFacturaMantenimiento
'                        FicheroExiste = IDOC.ImagenObjeto("VOL_MANTENIMIENTOS", IdFacturaMantenimiento, I)
'                        If (Dir(FicheroExiste)) = "" Then
'                            MsgBox "El fichero no se ha indexado correctamente, por favor compruebe la exitencia del siguiente fichero " & FicheroExiste
'                        End If
'
'                    Case 1
'                        'Indexar Factura de Siniestro
'                        IDOC.IndexarIDOC "VOL_SINIESTROS", IdFacturaSiniestro, IDOC.IdVOlumenIDOC("VOL_MANTENIMIENTOS"), Ruta, Fichero, Time
'                        IdFactura = IdFacturaSiniestro
'                        FicheroExiste = IDOC.ImagenObjeto("VOL_SINIESTROS", IdFacturaSiniestro, I)
'                        If (Dir(FicheroExiste)) = "" Then
'                            MsgBox "El fichero no se ha indexado correctamente, por favor compruebe la exitencia del siguiente fichero " & FicheroExiste
'                        End If
'
'                End Select
'                Cn.Execute "update auxiliar" & IdUsuario & " set estado='T' ,idobj=" & IdObj & " where ID=" & Rs!ID
'                Rs2.Open "select * from auxiliar" & IdUsuario & " where  ID=" & Rs!ID, Cn, 3, 1
'                If Not Rs2.EOF Then
'                    'Dim Sql As String
'                    Cn.Execute "update TIF set estado='T', idobj=" & IdObj & ",IDUSUARIO=" & IdUsuario & ", IDFACTURA=" & IdFactura & ",TIPOFACTURA='" & TipoFactura & "',FECHA='" & Date & "' where IDFICHERO=" & Rs!IDFICHERO
'                End If
'                Rs2.Close
'            ElseIf MsgBox("Desea agregar el archivo " & AdoFicheros.Recordset.Fields("nombreFICHERO") & "?", vbYesNo) = vbYes Then
'
'                Ruta = Dir1.Path
'                If right(Ruta, 1) <> "\" Then Ruta = Ruta & "\"
'                Ruta = Ruta & AdoFicheros.Recordset.Fields("nombreFICHERO")
'                Fichero = Rs!ID
'                Select Case TabFacturas.Tab
'                    Case 0
'                        'Indexar Factura de Mantenimiento
'                        IDOC.IndexarIDOC "VOL_MANTENIMIENTOS", IdFacturaMantenimiento, IDOC.IdVOlumenIDOC("VOL_MANTENIMIENTOS"), Ruta, Fichero, Time
'                        IdFactura = IdFacturaMantenimiento
'                        FicheroExiste = IDOC.ImagenObjeto("VOL_MANTENIMIENTOS", IdFacturaMantenimiento, I)
'                        If (Dir(FicheroExiste)) = "" Then
'                            MsgBox "El fichero no se ha indexado correctamente, por favor compruebe la exitencia del siguiente fichero " & FicheroExiste
'                        End If
'                    Case 1
'                        'Indexar Factura de Siniestro
'                        IDOC.IndexarIDOC "VOL_SINIESTROS", IdFacturaSiniestro, IDOC.IdVOlumenIDOC("VOL_MANTENIMIENTOS"), Ruta, Fichero, Time
'                        IdFactura = IdFacturaSiniestro
'                        FicheroExiste = IDOC.ImagenObjeto("VOL_SINIESTROS", IdFacturaSiniestro, I)
'                        If (Dir(FicheroExiste)) = "" Then
'                            MsgBox "El fichero no se ha indexado correctamente, por favor compruebe la exitencia del siguiente fichero " & FicheroExiste
'                        End If
'
'                End Select
'                    Cn.Execute "update auxiliar" & IdUsuario & " set estado='T' ,idobj=" & IdObj & " where ID=" & Rs!ID
'                    Rs2.Open "select * from auxiliar" & IdUsuario & " where  ID=" & Rs!ID, Cn, 3, 1
'                    If Not Rs2.EOF Then
'                        'Dim Sql As String
'                        Cn.Execute "update TIF set estado='T', idobj=" & IdObj & ",IDUSUARIO=" & IdUsuario & ", IDFACTURA=" & IdFactura & ",TIPOFACTURA='" & TipoFactura & "',FECHA='" & Date & "' where IDFICHERO=" & Rs!IDFICHERO
'                    End If
'                    Rs2.Close
'            End If
'        End If
'
''##################################################################################################################
''                                                                   CONTROL SOLAPAMIENTO IMAGENES
''##################################################################################################################
''
''            Rs2.Open "SELECT * FROM E_OBJE00 WHERE IDOBJ=" & idobj & " AND COMENTARIO='" & IdRuta & fichero & "'", Cn, 3, 1
''                Fich = Rs2!idficher
''            Rs2.Close
''            Rs2.Open "SELECT     COUNT(*) AS cuenta, IDVOL, IDFICHER, EXTEN From E_OBJE00 WHERE     (IDFICHER = '" & Fich & "') GROUP BY IDVOL, IDFICHER, EXTEN", Cn, 3, 1
''            Do While Not Rs2.EOF
''                Cuenta = Rs2!Cuenta
''                If Cuenta > 1 Then
''                    MsgBox "Revisar Imagen indexada!!!", vbExclamation
''                    Exit Sub
''                End If
''            Rs2.MoveNext
''            Loop
''            Rs2.Close
''##################################################################################################################
''                                                                   FIN CONTROL SOLAPAMIENTO IMAGENES
''##################################################################################################################
'        Rs.Close
'        Set Rs = Nothing
'        Dim R As New ADODB.Recordset
'        AdoFicheros.Refresh
'        Sql = "select max(id) from auxiliar" & IdUsuario & " where estado<>'I'"
'        R.Open "select max(id) from auxiliar" & IdUsuario & " where estado<>'I'", Cn, 3, 1
'            AdoFicheros.Recordset.Move R(0), 0
'        R.Close
'    IdFactura = -1
'    End If
'End Sub

Private Function DameListIndex(IdRuta As Double) As Double
'*** Devolvemos el menor ListIndex que su estado sea "I" (Intacto)
On Error Resume Next
 Dim Sql            As String
 Dim Rsficheros     As ADODB.Recordset
 
    Sql = "SELECT IDRUTA FROM RUTAS WHERE RUTA='" & File1.Path & "'"
    Set Rsficheros = New ADODB.Recordset
    Rsficheros.Open Sql, Cn, adOpenStatic, adLockReadOnly
    IdRuta = Rsficheros.Fields("IDRUTA")
    Rsficheros.Close
    Sql = "SELECT MIN(LISTINDEX) AS MINIMO FROM FICHEROS WHERE IDRUTA=" & IdRuta & " AND ESTADO='I'"
    Rsficheros.Open Sql, Cn, adOpenStatic, adLockReadOnly
    If (Rsficheros.EOF) Or IsNull(Rsficheros.Fields("MINIMO")) Then
        DameListIndex = -1
    Else
        DameListIndex = Rsficheros.Fields("MINIMO")
    End If
    
    'Cerramos el Recordset y liberamos la memoria que ocupaba
    Rsficheros.Close
    Set Rsficheros = Nothing
End Function

Private Sub RegistraFicheros()
 '*** Registramos los ficheros que tiene una Ruta a tratar ***
 Dim Sql                 As String
 Dim I                   As Double
Dim Rs As New ADODB.Recordset
    
    IdRuta = ObjHerramientas.FunAutoNumerico("RUTAS")
    While IdRuta = -1
        IdRuta = ObjHerramientas.FunAutoNumerico("RUTAS")
    Wend
    
    ' Guardamos la Ruta de la Carpeta a tratar en la tabla Rutas
    Rs.Open "select count(*) from rutas where ruta='" & File1.Path & "'", Cn, 3, 1
    If Rs(0) = 0 Then
        Sql = "INSERT INTO RUTAS (IDRUTA,RUTA) VALUES (" & IdRuta & ",'" & File1.Path & "')"
        Cn.Execute Sql
    Else
        Rs.Close
        Rs.Open "select  * from rutas where ruta='" & File1.Path & "'", Cn, 3, 1
        IdRuta = Rs(0)
    End If
    Rs.Close
    ' Creamos en la tabla Ficheros un registro por cada fichero que tenemos en la ruta
    
'    For i = 0 To File1.ListCount - 1
'     Dim Cuenta As Integer
'        Rs.Open "SELECT COUNT(*) AS CUENTA FROM FICHEROS WHERE IDRUTA=" & IdRuta & " AND LISTINDEX=" & i & " AND NOMBRE='" & File1.List(i) & "'", Cn, 3, 1
'            If Rs(0) = 0 Then
'                Sql = "INSERT INTO FICHEROS (IDRUTA,LISTINDEX,ESTADO,NOMBRE) VALUES (" & IdRuta & "," & i & ",'" & "I" & "','" & File1.List(i) & "')"
'                Cn.Execute Sql
'            End If
'        Rs.Close
'    Next i

'    For i = 0 To File1.ListCount - 1
'        Sql = "INSERT INTO FICHEROS (IDRUTA,LISTINDEX,ESTADO,NOMBRE) VALUES (" & IdRuta & "," & i & ",'" & "I" & "','" & File1.List(i) & "')"
'        Cn.Execute Sql
'    Next i
   
End Sub

Private Sub ModoEdicionMantenimiento()

    CmdManAlta.Enabled = False
    CmdManBaja.Enabled = False
    CmdManModificar.Enabled = False
    CmdManAceptar.Enabled = True
    CmdManCancelar.Enabled = True
    CmdManApartar.Enabled = True
    CmdMaeEmpresas.Enabled = True
    CmdMas.Enabled = True
    CmdDesglose.Enabled = True
    FraCabMantenimiento.Enabled = True
    CmdExportar.Enabled = False
    CmdOrigen.Enabled = False
    TabFacturas.TabEnabled(1) = False
    TabFacturas.TabEnabled(2) = False
    ModoReposoDetallesMantenimiento
End Sub

Private Sub ModoReposoMantenimiento()
    
    CmdManAlta.Enabled = True
    CmdManBaja.Enabled = True
    CmdManModificar.Enabled = True
    CmdManAceptar.Enabled = False
    CmdManCancelar.Enabled = False
    CmdManApartar.Enabled = False
    CmdMaeEmpresas.Enabled = False
    CmdMas.Enabled = False
    CmdDetAlta.Enabled = False
    CmdDetBaja.Enabled = False
    CmdDesglose.Enabled = False
    CmdDetModificacion.Enabled = False
    CmdDetAceptar.Enabled = False
    CmdDetCancelar.Enabled = False
    FraCabMantenimiento.Enabled = False
    CmdExportar.Enabled = True
    CmdOrigen.Enabled = True
    TabFacturas.TabEnabled(1) = True
    TabFacturas.TabEnabled(2) = True
    ChkRecMan.Enabled = False
End Sub

Private Sub LimpiarMantenimiento()
   'Limpiamos la Cabecera
    TxtFecFac = ""
    TxtFacAutorizacion = ""
    TxtFacNumero = ""
    TxtFacBase = ""
    TxtFacTotal = ""
    txtCriterioCaja = ""
    CmbIva.ListIndex = CmbIva.ListCount - 1
    TxtFacIva = ""
    TxtFacDescripcion = ""
    TxtMatricula = ""
   ' TxtManFecRecep = ""
   'Limpiamos los Detalles
    TxtDetAutorizacion = ""
    TxtDetCodDesglose = ""
    TxtDetDescripcion = ""
    TxtDetBase = ""
    CargaGrdMantenimiento IdFacturaMantenimiento
End Sub

Private Sub ModoEdicionDetallesMantenimiento()
    CmdManAlta.Enabled = False
    CmdManBaja.Enabled = False
    CmdManModificar.Enabled = False
    CmdManAceptar.Enabled = False
    CmdManCancelar.Enabled = False
    CmdDetAlta.Enabled = False
    CmdDetBaja.Enabled = False
    FraDetMantenimiento.Enabled = True
    CmdMaeEmpresas.Enabled = False
    CmdMas.Enabled = False
    CmdManApartar.Enabled = False
    CmdDetModificacion.Enabled = False
    CmdDetAceptar.Enabled = True
    CmdDetCancelar.Enabled = True
    FraCabMantenimiento.Enabled = False
    
End Sub

Private Sub ModoReposoDetallesMantenimiento()
    CmdManAlta.Enabled = False
    CmdManBaja.Enabled = False
    CmdManModificar.Enabled = False
    CmdManAceptar.Enabled = True
    CmdManCancelar.Enabled = True
    CmdMas.Enabled = True
    CmdDetAlta.Enabled = True
    FraDetMantenimiento.Enabled = False
    CmdMaeEmpresas.Enabled = True
    CmdDetBaja.Enabled = True
    CmdManApartar.Enabled = True
    CmdDetModificacion.Enabled = True
    CmdDetAceptar.Enabled = False
    CmdDetCancelar.Enabled = False
    FraCabMantenimiento.Enabled = True
End Sub
 Private Sub LimpiarDetMant()
    TxtDetAutorizacion = TxtFacAutorizacion.text
    TxtDetCodDesglose = ""
    TxtDetDescripcion = ""
    TxtDetBase = ""
 End Sub
Private Sub CargaGrdMantenimiento(ID As Double)
 Dim StrSql             As String
 
    StrSql = "SELECT * FROM DETALLES_MANTENIMIENTO WHERE IDFACTURA=" & ID
    AdoMantenimiento.RecordSource = StrSql
    AdoMantenimiento.Refresh
End Sub

'******************************************************************************************************
'******************************************************************************************************
'*                                  GESTION DE FACTURAS DE SINIESTROS                                 *
'******************************************************************************************************
'******************************************************************************************************

Private Sub ModoEdicionSiniestro()
    'Frame4.Visible = False
    CmdSinAlta.Enabled = False
    CmdSinBaja.Enabled = False
    CmdSinModificar.Enabled = False
    CmdSinAceptar.Enabled = True
    CmdSinCancelar.Enabled = True
    CmdSinApartar.Enabled = True
    CmdExportar.Enabled = False
    CmdOrigen.Enabled = False
    CmdMas.Enabled = True
    CmdMaeEmpresas2.Enabled = True
    TabFacturas.TabEnabled(0) = False
    TabFacturas.TabEnabled(2) = False
    FraCabSin.Enabled = True
    CmdDetSinAlta.Enabled = True
    CmdDetSinBaja.Enabled = True
    CmdDetSinModificar.Enabled = True
    CmdDetSinAceptar.Enabled = False
    CmdDetSinCancelar.Enabled = False
    HabilitaSiniestro True
End Sub

Private Sub ModoReposoSiniestro()
    Frame4.Visible = False
    CmdSinAlta.Enabled = True
    CmdSinBaja.Enabled = True
    CmdSinModificar.Enabled = True
    CmdSinAceptar.Enabled = False
    CmdSinCancelar.Enabled = False
    CmdSinApartar.Enabled = False
    CmdExportar.Enabled = True
    CmdMaeEmpresas2.Enabled = False
    CmdOrigen.Enabled = True
    CmdMas.Enabled = False
    TabFacturas.TabEnabled(0) = True
    TabFacturas.TabEnabled(2) = True
    FraCabSin.Enabled = False
    CmdDetSinAlta.Enabled = False
    CmdDetSinBaja.Enabled = False
    CmdDetSinModificar.Enabled = False
    CmdDetSinAceptar.Enabled = True
    CmdDetSinCancelar.Enabled = True
    HabilitaSiniestro False
End Sub

Private Sub LimpiarSiniestro()
    TxtSinFec = ""
    TxtSinAut = ""
    TxtSinNum = ""
    TxtSinBase = ""
    TxtSinDto = ""
    TxtSinTot = ""
    txtCriterioCajaSin = ""
    TxtSinDes = ""
    CmbSinIva.ListIndex = CmbSinIva.ListCount - 1
    TxtSinIva = ""
    TxtMatriculaSiniestro = ""
    'TxtSinFecRecep = ""
    LimpìarDetSiniestro
    AdoSiniestros.RecordSource = "SELECT * FROM DETALLES_SINIESTRO WHERE IDFACTURA =" & IdFacturaSiniestro
End Sub

Private Sub LimpìarDetSiniestro()
    TxtDetSinAut = ""
    TxtDetSinDto = ""
    TxtDetSinMan = ""
    TxtDetSinPie = ""
    TxtDetSinRep = ""
    TxtDetSinHor = ""
    TxtDetSinBase = ""
    TxtDetSinDtoMan = ""
    TxtDetSinDtoPie = ""
    TxtDetSinNum = ""
    LblSumaBase = ""
    'AdoSiniestros.RecordSource = "SELECT * FROM DETALLES_SINIESTRO WHERE IDFACTURA =-1"
    'AdoSiniestros.Refresh

End Sub

Private Sub CargaGrdSiniestro(IdSin As Double)
 Dim Sql            As String
    
    Sql = "SELECT * FROM DETALLES_SINIESTRO WHERE IDFACTURA =" & IdSin
    AdoSiniestros.RecordSource = Sql
    AdoSiniestros.Refresh
    
End Sub

Private Sub CmdSinAlta_Click()
'*** Comenzamos el Alta de una Factura de Siniestro ***
Error = False
ChkRecupera.Visible = False
LblMotivo.Visible = False
lblpag1.Caption = ""
lblpag3.Caption = ""
Dim II As Integer
    IdFacturaSiniestro = -1
'    Do While IdFacturaSiniestro = -1
'        ii = ii + 1
'        IdFacturaSiniestro = ObjHerramientas.FunAutoNumerico("FACTURAS_SINIESTRO")
'        If ii > 100 Then
'            MsgBox "No se puede iniciar el Alta por concurrencia de Usuarios, inténtelo de nuevo", vbInformation, "No se puede iniciar el Alta"
'            Exit Sub
'        End If
'    Loop
    AccionSin = "Alta"
    'Vamos a ver si los ficheros son Tif
'    If AdoFicheros.Recordset.EOF Then
    ' joaquin
'            If UCase(Right(AdoFicheros.Recordset.Fields("nombre"), 3)) <> "TIF" Then
'            'Si no es TIF nos vamos
'            MsgBox "Los ficheros a tratar deben ser TIF, seleccione una carpeta con este tipo de Ficheros", vbInformation, "Ficheros no válidos"
'            Exit Sub
'            End If
'    End If
    TxtSinNif = ""
    FrmEmpresas.PrpTipoFactura = "S"
    FrmEmpresas.Show vbModal
    ModoEdicionSiniestro
    LimpiarSiniestro
    IdFacturaSiniestro = "-" & IdUsuario
    LimpìarDetSiniestro
    TxtSinFec.SetFocus
    CargaGrdSiniestro IdFacturaSiniestro
End Sub
Private Sub HabilitaSiniestro(Valor As Boolean)
    TxtSinAut.Enabled = Valor
    TxtSinBase.Enabled = Valor
    TxtSinDes.Enabled = Valor
    TxtSinDto.Enabled = Valor
    TxtSinFec.Enabled = Valor
    TxtSinIva.Enabled = Valor
    TxtSinNum.Enabled = Valor
    TxtSinTot.Enabled = Valor
    CmbSinIva.Enabled = Valor
End Sub
Private Sub CmdSinBaja_Click()
    If IdFacturaSiniestro = -1 Then
        MsgBox "Para dar de baja una Factura debe tenerla cargada previamente", vbInformation, "No hay ninguna factura cargada"
    Else
        If MsgBox("¿Confirma la baja de la Factura: " & TxtFacDescripcion & "?", vbQuestion + vbYesNo, "Confirmación de Baja") = vbYes Then
        Eliminar = True
        CmdBorraTodo_Click
        BajaSiniestro
        LimpiarSiniestro
        'AxView.Visualizar "Navegador", Trim(File1.Path & File1.FileName)
        OptTipo(1).value = True
        CmdBuscar_Click
        CmdDetSinCancelar_Click
        CmdSinCancelar_Click
        IdFacturaSiniestro = -1
        Eliminar = False
     End If
    End If
End Sub

Private Sub BajaSiniestro()
'*** Damos de baja la Factura presentada en la pantalla ***
 Dim Sql                As String

 Dim Rs As New ADODB.Recordset
 Dim Rs2 As New ADODB.Recordset
 Dim Pagina As Integer
 Dim Fich As String
 Dim Exten As String
 Dim Tabla As String
 Dim Ima As String
 Dim ID As Double
 
 Tabla = "VOL_SINIESTROS"
        Sql = "DELETE FROM DETALLES_SINIESTRO WHERE IDFACTURA=" & IdFacturaSiniestro
        Cn.Execute Sql
        Sql = "DELETE FROM FACTURAS_SINIESTRO WHERE IDFACTURA=" & IdFacturaSiniestro
        Cn.Execute Sql
        'AdoFicheros.Refresh
        
        
'        Rs.Open "select * from e_obje00 where idficha=" & IdFacturaSiniestro & " and idtbl=2", Cn, 3, 1
'        pagina = CInt(lblpag1)
'        Do While Not Rs.EOF
'            Ima = IDOC.ImagenObjeto(tabla, IdFacturaSiniestro, pagina)
'
''            Fich = Right(Ima, 12)
''            Fich = Left(Fich, 8)
''            Exten = Right(Ima, 3)
''
''            Rs2.Open "select * from e_obje00 where idficher='" & Fich & "' and exten='" & Exten & "' and idtbl=2", Cn, 3, 1
''                ID = Rs2!IdObj
''            Rs2.Close
'
'            Cn.Execute "UPDATE  TIF SET ESTADO='I' , idobj=0 WHERE idfactura=" & IdFacturaSiniestro & " and tipofactura='S'"
'            Rs2.Open "SELECT * FROM TIF WHERE IDFACTURA=" & IdFacturaSiniestro & " and tipofactura='S'", Cn, 3, 1
'                Do While Not Rs2.EOF
'                    Cn.Execute "UPDATE  AUXILIAR" & IdUsuario & " SET ESTADO='I' , idobj=0 WHERE IDFICHERO=" & Rs2!IDFICHERO
'                    Rs2.MoveNext
'                Loop
'            Rs2.Close
'
'            AxView.Visualizar "Visualizador", ""
'            Kill Ima
'            Ima = ""
'            pagina = pagina + 1
'            Rs.MoveNext
'        Loop
'        Rs.Close
'
'        IDOC.BorrarUD "VOL_SINIESTROS", IdFacturaSiniestro, -1, 1
'        lblpag1.Caption = ""
'        lblpag3.Caption = ""
'
'        AdoFicheros.Refresh
'
'        Dim R As New ADODB.Recordset
'        'AdoFicheros.Refresh
'        'SQL = "select max(id) from auxiliar" & IdUsuario & " where estado<>'I'"
'        R.Open "select max(id) from auxiliar" & IdUsuario & " where estado<>'I'", Cn, 3, 1
'            On Error Resume Next
'            AdoFicheros.Recordset.Move R(0), 0
'        R.Close

End Sub

Private Sub CmdSinModificar_Click()
    '*** Modificamos una Factura de Siniestro ***
    If IdFacturaSiniestro = -1 Then
        MsgBox "Para modificar una Factura debe tenerla cargada previamente", vbInformation, "No hay ninguna factura cargada"
    Else
        AccionSin = "Modificar"
        ModoEdicionSiniestro
        ChkRecupera.Enabled = True
        ChkRecupera.value = 0
    End If
End Sub
Private Sub GrabaSiniestro()
    If AccionSin = "Alta" Then
        AltaSiniestro
        IndexarFactura
    Else
        ModificacionSiniestro
    End If
End Sub
Private Sub CmdSinAceptar_Click()
Dim MensajeCalculo          As String
Dim Rs As New ADODB.Recordset
'Select Case AccionSin
'        Case "Alta"
            If TxtSinFecRecep.text = "__/__/__" Then
                MsgBox ("El campo Fecha de Recepción es obligatorio, por favor rellenelo")
                TxtSinFecRecep.SetFocus
                Exit Sub
            End If
            If ObligadosCabeceraSin = "" Then
                CambioDirectorio = True
                If AdoSiniestros.Recordset.RecordCount = 0 Then
                    On Error Resume Next
                    AdoFicheros.Recordset.MoveNext
                    AdoFicheros.Recordset.MovePrevious
                    If AccionSin = "Alta" Then
                        Rs.Open "select count(*) from auxiliar" & IdUsuario & " where elige<>0", Cn, 3, 1
                            If Rs(0) = 0 Then
                                MsgBox ("No se puede grabar ninguna factura sin imagen asociada. por favor seleccione la imagen a indexar con esta factura")
                                Error = True
                                Exit Sub
                            End If
                        Rs.Close
                    End If
                        If MsgBox("La Factura no tiene lineas de detalle, ¿Desea registrarla de todos modos?", vbQuestion + vbYesNo, "Factura sin Detalles") = vbYes Then
                            GrabaSiniestro
                            LimpiarSiniestro
                            LimpìarDetSiniestro
                            CargaGrdSiniestro -1985
                            ModoReposoDetSin
                            IdFacturaSiniestro = -1
                            ModoReposoSiniestro
                        End If
                    'End If
                Else
                'Comprobamos que tenemos descuentos iguales para las mismo tipo de lineas de detalle
                'Comprobar si hay descuento en cabecera y detalles que esté bien aplicado
                    If AccionSin = "Alta" Then
                        On Error Resume Next
                        AdoFicheros.Recordset.MoveNext
                        AdoFicheros.Recordset.MovePrevious
                        Rs.Open "select count(*) from auxiliar" & IdUsuario & " where elige<>0 ", Cn, 3, 1
                            If Rs(0) = 0 Then
                                MsgBox ("No se puede grabar ninguna factura sin imagen asociada. por favor seleccione la imagen a indexar con esta factura")
                                Error = True
                                Rs.Close
                                Exit Sub
                            End If
                        Rs.Close
                    End If
                    If Not DescuentosIguales Then
                        MsgBox "No puede haber descuentos diferentes para un mismo tipo de líneas de detalle " & vbNewLine & _
                               "Repase la factura y si ha introducido los valores correctamente Recházela indicando este motivo", vbCritical, "Factura Incorrecta"
                    ElseIf TxtSinBase <> CalculaTotalSiniestro2 Then
                        MensajeCalculo = "Se debe cumplir la igualdad; Importe Base = [((mano obra * nº horas) - dto) + ((piezas * nº piezas)- dto) + reparacion ] " & vbNewLine & _
                                "y los datos actuales son:" & vbNewLine & _
                                "                   Importe Base = " & TxtSinBase & vbNewLine & _
                                "                   [((mano obra * nº horas) - dto) + ((piezas * nº piezas)- dto) + reparacion ] = " & CalculaTotalSiniestro & vbNewLine & vbNewLine & _
                                "Si la factura esta bien pinche en ACEPTAR y la factura se archivará como correcta, en caso contrario" & vbNewLine & _
                                "                pinche en CANCELAR y podrá rechazarla indicando el motivo"
                                
                         If MsgBox(MensajeCalculo, 257 + vbCritical, "Factura Incorrecta") = vbOK Then
                                GrabaSiniestro
                                ModoReposoSiniestro
                                LimpiarSiniestro
                                IdFacturaSiniestro = -1
                        End If
                    ElseIf DescuentoCabeceraErroneo Then
                        If MsgBox("Al calcular el importe total aplicando el descuento de la cabecera no se corresponde con el introducido " & vbNewLine & _
                               "Repase la factura .Si Acepta se grabará como correcta , sino Rechácela indicando este motivo", vbCritical + 257, "Factura Incorrecta") = vbOK Then
                                GrabaSiniestro
                                ModoReposoSiniestro
                                LimpiarSiniestro
                                IdFacturaSiniestro = -1
                        End If
                    Else
                        GrabaSiniestro
                        ModoReposoSiniestro
                        LimpiarSiniestro
                        IdFacturaSiniestro = -1
                    End If
                End If
            Else
               MsgBox "No puede dejar en blanco el campo: " & ObligadosCabeceraSin, vbInformation, "Introduzca valor"
            End If
'        Case "Modificar"
'            If ObligadosCabeceraSin = "" Then
'                If AdoSiniestros.Recordset.RecordCount = 0 Then
'                    If MsgBox("La Factura no tiene lineas de detalle, ¿Desea registrarla de todos modos?", vbQuestion + vbYesNo, "Factura sin Detalles") = vbYes Then
'                        ModificacionSiniestro
'                        ModoReposoSiniestro
'                        ChkRecupera.Visible = False
'                        'IndexarFacturaMod
'                        IdFacturaSiniestro = -1
'                    End If
'                Else
'                        ModificacionSiniestro
'                        ModoReposoSiniestro
'                        ChkRecupera.Visible = False
'                        'IndexarFacturaMod
'                        IdFacturaSiniestro = -1
'                End If
'            Else
'               MsgBox "No puede dejar en blanco el campo: " & ObligadosCabeceraSin, vbInformation, "Introduzca valor"
'            End If
'    End Select
    
'    On Error Resume Next
'    AdoFicheros.RecordSource = "select * from auxiliar" & IdUsuario & " order by nombrefichero"
'    AdoFicheros.Refresh

    Dim R As New ADODB.Recordset
    AdoFicheros.Refresh
    R.Open "select max(id) from auxiliar" & IdUsuario & " where estado<>'I'", Cn, 3, 1
        On Error Resume Next
        AdoFicheros.Recordset.Move R(0), 0
    R.Close
    Error = False
End Sub

Private Function DescuentoCabeceraErroneo() As Boolean
 'Devolvemos True si esta mal calculado el descuento en la cabecera
 Dim RsDetalles                 As ADODB.Recordset
 Dim Sql                        As String
 Dim BaseSumada                 As Double
 Dim Total                      As Double
 Dim CalculoDelTotal            As Double
 Dim BaseConDescuento           As Double
    If TxtSinDto = "" Or TxtSinDto = 0 Then
        DescuentoCabeceraErroneo = False
        Exit Function
    End If
    Sql = "SELECT SUM(BASE) AS SUMBASE FROM DETALLES_SINIESTRO WHERE IDFACTURA=" & IdFacturaSiniestro
    Set RsDetalles = New ADODB.Recordset
    RsDetalles.Open Sql, Cn, adOpenStatic, adLockReadOnly
    BaseSumada = format(CDbl(RsDetalles.Fields("SUMBASE")), "#0.00")
    RsDetalles.Close
    Set RsDetalles = Nothing
    Total = format(CDbl(TxtSinTot), "#0.00")
    BaseConDescuento = format(BaseSumada - ((BaseSumada * TxtSinDto) / 100), "#0.00")
    CalculoDelTotal = format(BaseConDescuento + ((BaseConDescuento * CmbSinIva.List(CmbSinIva.ListIndex)) / 100), "#0.00")
    If Total <> CalculoDelTotal Then
        DescuentoCabeceraErroneo = True
    Else
        DescuentoCabeceraErroneo = False
    End If
End Function
Private Function DescuentosIguales() As Boolean
'Comprobamos que las lineas del mismo si tienen descuento sea el mismo, si todo esta bien devolvemos True
 Dim Sql                As String
 Dim RsDetalles         As ADODB.Recordset
 Dim DtoMo              As Double
 Dim DtoPiezas          As Double
 
    '1.- Comprobamos el decuento en líneas de detalle de MO
    DtoMo = 0
    Sql = "SELECT DTO_MANO_OBRA FROM DETALLES_SINIESTRO WHERE MANO_OBRA <> 0 AND IDFACTURA=" & IdFacturaSiniestro
    Set RsDetalles = New ADODB.Recordset
    RsDetalles.Open Sql, Cn, adOpenStatic, adLockReadOnly
    If Not RsDetalles.EOF Then
     'Tenemos líneas de detalle de mano de obra
        DtoMo = format(RsDetalles.Fields("DTO_MANO_OBRA"), "#0.00")
        RsDetalles.MoveNext
        While Not RsDetalles.EOF
            If DtoMo <> format(RsDetalles.Fields("DTO_MANO_OBRA"), "#0.00") Then GoTo Error
            RsDetalles.MoveNext
        Wend
    End If
    RsDetalles.Close
    '2.- Comprobamos el decuento en líneas de detalle de Piezas
    DtoPiezas = 0
    Sql = "SELECT DTO_PIEZAS FROM DETALLES_SINIESTRO WHERE PIEZAS <> 0 AND IDFACTURA=" & IdFacturaSiniestro
    RsDetalles.Open Sql, Cn, adOpenStatic, adLockReadOnly
    If Not RsDetalles.EOF Then
     'Tenemos líneas de detalle de piezas
        DtoPiezas = format(RsDetalles.Fields("DTO_PIEZAS"), "#0.00")
        RsDetalles.MoveNext
        While Not RsDetalles.EOF
            If DtoPiezas <> format(RsDetalles.Fields("DTO_PIEZAS"), "#0.00") Then GoTo Error
            RsDetalles.MoveNext
        Wend
    End If
    'Si hemos llegado hasta aqui todo ha ido bien => Devolvemos True
    DescuentosIguales = True
    RsDetalles.Close
    Set RsDetalles = Nothing
Exit Function
Error:
    'Si hemos saltado a la etiqueta es por que encontramos descuentos diferentes => Devolvemos False
    DescuentosIguales = False
    RsDetalles.Close
    Set RsDetalles = Nothing
End Function
Private Function CalculaTotalSiniestro2() As Double
Dim Sql             As String
Dim Rs              As ADODB.Recordset
Dim Calculo         As Double
    Sql = "SELECT * FROM DETALLES_SINIESTRO WHERE IDFACTURA=" & IdFacturaSiniestro
    Set Rs = New ADODB.Recordset
    Rs.Open Sql, Cn, adOpenStatic, adLockReadOnly
    Calculo = 0
    While Not Rs.EOF
        Calculo = Calculo + Rs.Fields("BASE")
        Rs.MoveNext
    Wend
    
    Calculo = format(Calculo, "#0.00")
    CalculaTotalSiniestro2 = Calculo
End Function

Private Sub CmdSinCancelar_Click()
   Dim Sql                As String
'    Select Case AccionMant
'        Case "Alta"
'               'Hay que eliminar de la BD las lineas de Detalle que pudieran existir
'               Sql = "DELETE FROM DETALLES_SINIESTRO WHERE IDFACTURA=" & IdFacturaSiniestro
'               Cn.Execute Sql
'        Case "Modificacion"
'            'Solo limpiamos las cajas y ponemos la siguiente Factura a tratar
'    End Select
    File1.ListIndex = DameListIndex(DameIdRuta)
    IdFacturaSiniestro = -1
    LimpiarSiniestro
    LimpìarDetSiniestro
    ModoReposoSiniestro
    Cn.Execute "delete from detalles_siniestro where idfactura=-" & IdUsuario
    AdoSiniestros.RecordSource = "SELECT * FROM DETALLES_SINIESTRO WHERE IDFACTURA =-1"
    AdoSiniestros.Refresh

    CmdDetSinAceptar.Enabled = False
    CmdDetSinCancelar.Enabled = False
    CmdDetSinAlta.Enabled = True
    CmdDetSinBaja.Enabled = True
    CmdDetSinModificar.Enabled = True

End Sub

Private Sub CmdDetSinAlta_Click()
'*** Alta de Detalle de Siniestro ***
    
    If Len(TxtSinAut.text) <> 8 Then
        MsgBox "La autorizacion no tiene 8 digitos"
        Exit Sub
    End If

    If ObligadosCabeceraSin = "" Then
        ModoEdicionDetSiniestro
        LimpìarDetSiniestro
        TxtDetSinDto.SetFocus
        AccionDetSin = "Alta"
        TxtDetSinAut = TxtSinAut
    Else
        MsgBox "Rellene los campos de la Cabecera de la factura antes de rellenar los detalles", vbInformation
    End If
    VengoDetalle = False
    FraCondEco.Visible = True
    
End Sub
Private Sub CmdDetSinBaja_Click()
 Dim Sql            As String
    If AdoSiniestros.Recordset.EOF Then
        MsgBox "No hay ningún registro seleccionado para poder ser borrado", vbInformation, "No se puede realizar el borrado"
        Exit Sub
    End If
    If MsgBox("¿Confirma el borrado de la línea de Detalle?", vbQuestion + vbYesNo, "Confirmación de borrado") = vbYes Then
        Sql = "DELETE FROM DETALLES_SINIESTRO WHERE IDDETALLE=" & AdoSiniestros.Recordset.Fields("IDDETALLE")
        Cn.Execute Sql
        CargaGrdSiniestro IdFacturaSiniestro
    End If
    CmdDetSinAceptar.Enabled = False
    CmdDetSinCancelar.Enabled = False
    CmdDetSinAlta.Enabled = True
    CmdDetSinModificar.Enabled = True
    CmdSinAceptar.Enabled = True
    CmdSinCancelar.Enabled = True
End Sub

Private Sub CmdDetSinModificar_Click()
   If AdoSiniestros.Recordset.EOF Then
        MsgBox "No hay ningún registro seleccionado para poder ser borrado", vbInformation, "No se puede realizar el borrado"
        Exit Sub
    End If
    ModoEdicionDetSiniestro
    CmdDetSinBaja.Enabled = True
    AccionDetSin = "Modificacion"
    TxtDetSinAut.SetFocus
End Sub

Private Sub CmdDetSinAceptar_Click()
Dim II As Integer
Dim Rs As New ADODB.Recordset
    Select Case AccionDetSin
        
        Case "Alta"
            If ObligatoriosDetSin = "" Then
'                ii = 0
'                IdDetalleSiniestro = -1
'                Do While IdDetalleSiniestro = -1
'                    ii = ii + 1
'                    IdDetalleSiniestro = ObjHerramientas.FunAutoNumerico("DETALLES_SINIESTRO")
'                    If ii > 100 Then
'                        MsgBox "No se puede realizar el Alta del detalle de Factura por concurrencia de usuarios, inténtelo de nuevo", vbInformation, "Vuelva a intentarlo"
'                        Exit Sub
'                    End If
'                Loop
                If LineaSiniestroValida Then
                    'El Calculo de linea es válido procedemos a registrar la linea de factura
                    AltaDetSin
                    ModoReposoDetSin
                    CargaGrdSiniestro IdFacturaSiniestro
                    CmdDetSinAlta.SetFocus
                End If
            Else
                MsgBox "No puede dejar en blanco el campo: " & ObligatoriosDetSin, vbInformation, "Introduzca valor"
            End If
        Case "Modificacion"
            If ObligatoriosDetSin = "" Then
                If LineaSiniestroValida Then
                    ModifDetSin
                    ModoReposoDetSin
                    CargaGrdSiniestro IdFacturaSiniestro
                    CmdDetSinAlta.SetFocus
                End If
            Else
                MsgBox "No puede dejar en blanco el campo: " & ObligatoriosDetSin, vbInformation, "Introduzca valor"
            End If
    End Select
    Rs.Open " SELECT     SUM(BASE) AS base From DETALLES_SINIESTRO Where (IdFactura = -" & IdUsuActivo & ")", Cn, 3, 1
        If Not IsNull(Rs!Base) Then
            LblSumaBase = Rs!Base
        Else
            LblSumaBase = ""
        End If
    Rs.Close
    FraCondEco.Visible = False
End Sub

Private Function LineaSiniestroValida() As Boolean
On Error GoTo VerError
Dim CalculoLinea            As Double
Dim TipoLinea               As String
'Devolvemos True si la linea es válida, en caso contrario mostramos mensaje y devolvemos False
    'Si no tenemos Importe Base de linea nos vamos
    TxtForm TxtDetSinBase
    If TxtDetSinBase = "" = True Then
        MsgBox "No ha introducido el valor del Importe Base de la linea de detalle", vbExclamation, "Introduzca Importe Base de linea"
        LineaSiniestroValida = False
        Exit Function
    End If
    'Tenemos que ver de que tipo es la linea
    If Trim(TxtDetSinPie.text) <> "" And Val(Replace(TxtDetSinPie.text, ",", ".")) <> 0 Then
        'La linea es de Piezas
        TipoLinea = "Piezas"
        If Trim(TxtDetSinDtoPie) <> "" And Val(TxtDetSinDtoPie) <> 0 Then
            'La linea tiene descuento
            CalculoLinea = TxtDetSinPie.text - (TxtDetSinPie.text * TxtDetSinDtoPie) / 100
        Else
            CalculoLinea = TxtDetSinPie
        End If
        CalculoLinea = CalculoLinea * CDbl(TxtDetSinNum)
    ElseIf Trim(TxtDetSinMan) <> "" And Val(Replace(TxtDetSinMan, ",", ".")) <> 0 Then
        'La linea es de Mano de Obra
        Dim Rs As ADODB.Recordset
        Set Rs = AdoSiniestros.Recordset.Clone
        Do Until Rs.EOF
            If Val(Replace(TxtDetSinMan, ",", ".")) <> Rs!mano_obra And Rs!mano_obra <> 0 Then
                LineaSiniestroValida = False
                Rs.Close
                Set Rs = Nothing
                MsgBox ("Ya existe una mano de obra con distinto importe")
                Exit Function
            End If
            Rs.MoveNext
        Loop
        Rs.Close
        Set Rs = Nothing
        TipoLinea = "Mano de Obra"
        If Trim(TxtDetSinDtoMan) <> "" And TxtDetSinDtoMan <> 0 Then
            'La linea tiene descuento
            CalculoLinea = TxtDetSinMan - ((TxtDetSinMan * TxtDetSinDtoMan) / 100)
        Else
            CalculoLinea = TxtDetSinMan
        End If
        CalculoLinea = CalculoLinea * TxtDetSinHor
    ElseIf Trim(TxtDetSinRep) <> "" Then
        'La linea es de Reparación
        TipoLinea = "Reparacion"
        CalculoLinea = TxtDetSinRep
    End If
    'Formateamos el cálculo de línea con 2 decimales
    CalculoLinea = format(CalculoLinea, "#0.00")
    If format(TxtDetSinBase, "#0.00") = CalculoLinea Then
        LineaSiniestroValida = True
    Else
        If MsgBox("La Linea corresponde al concepto: " & TipoLinea & vbNewLine & vbNewLine & _
        "El cálculo da como resultado: " & CalculoLinea & vbNewLine & "El importe base es de: " & TxtDetSinBase & vbNewLine & vbNewLine & _
        "Si pincha en Aceptar se aceptará la linea tal y como está, si pincha en Cancelar podrá modificarla", 257 + vbExclamation, "Revise la linea de detalle") = vbOK Then
            LineaSiniestroValida = True
        Else
            LineaSiniestroValida = False
        End If
    End If
Exit Function
VerError:
    If Err.Number = 94 Then
        Select Case TipoLinea
            Case "Piezas"
                MsgBox "Introduzca el Número de piezas", vbInformation, "Falta Número de Piezas"
            Case "Mano de Obra"
                MsgBox "Introduzca el Número de Horas", vbInformation, "Falta Número de Horas"
        End Select
        LineaSiniestroValida = False
        Exit Function
    Else
        'Continuamos en la linea siguiente a la que causó el error
        Resume Next
    End If
End Function

Private Function ObligadosCabeceraSin() As String
'*** Campos Obligatorios de la Cabecera de Factura de Siniestro ***
    If TxtSinNif.text = "" Then
        ObligadosCabeceraSin = "NIF"
        TxtSinNif.SetFocus
        Exit Function
    ElseIf TxtSinFec = "" Then
        ObligadosCabeceraSin = "Fecha de Factura"
        TxtSinFec.SetFocus
        Exit Function
    ElseIf TxtSinAut = "" Then
        ObligadosCabeceraSin = "Número de Autorización"
        TxtSinAut.SetFocus
        Exit Function
    ElseIf TxtSinNum = "" Then
        ObligadosCabeceraSin = "Número de Factura"
        TxtSinNum.SetFocus
        Exit Function
    ElseIf TxtSinBase = "" Then
        ObligadosCabeceraSin = "Importe Base"
        TxtSinBase.SetFocus
        Exit Function
    ElseIf TxtSinTot = "" Then
        ObligadosCabeceraSin = "Importe Total"
        TxtSinTot.SetFocus
        Exit Function
    ElseIf TxtSinIva = "" Then
        ObligadosCabeceraSin = "Importe IVA"
        TxtSinIva.SetFocus
        Exit Function
    ElseIf CmbSinIva.ListIndex = -1 Then
        ObligadosCabeceraSin = "Porcentaje de IVA"
        CmbSinIva.SetFocus
        Exit Function
    End If
End Function

Private Function ObligatoriosDetSin() As String
'*** Campos Obligatorios de Detalles de Factura de Siniestro ***
    If TxtDetSinAut = "" Then
        ObligatoriosDetSin = "Número de Autorización"
        TxtDetSinAut.SetFocus
        Exit Function
    ElseIf TxtDetSinBase = "" Then
        ObligatoriosDetSin = "Importe Base"
        TxtDetSinBase.SetFocus
        Exit Function
    End If
End Function
Private Sub ModificacionSiniestro()
'*** Modifcamos una Factura de Siniestro ***
 Dim Sql            As String
 Dim Descripcion    As String
 Dim I As Integer
 Dim IPag As Integer
 Dim Archivo    As String
 Dim Rs As New ADODB.Recordset
 Dim Rs2 As New ADODB.Recordset
    
    Descripcion = TxtSinDes
    If Descripcion = "" Then Descripcion = "Factura de Siniestro"
    If TxtSinDto = "" Then TxtSinDto = 0
    ObjHerramientas.SubCambiarCaracter FrmFacturas, "'", "´"
    Sql = "UPDATE FACTURAS_SINIESTRO SET " & _
          "MATRICULA='" & TxtMatriculaSiniestro & "'," & _
          "NUM_AUTORIZACION='" & TxtSinAut & "'," & _
          "FECHA='" & TxtSinFec & "'," & _
          "NUM_FACTURA='" & TxtSinNum & "'," & _
          "DESCRIPCION='" & Descripcion & "'," & _
          "DTO=" & Replace(TxtSinDto, ",", ".") & "," & _
          "IVA=" & Replace(CmbSinIva.List(CmbSinIva.ListIndex), ",", ".") & "," & _
          "BASE=" & Replace(TxtSinBase, ",", ".") & "," & _
          "IMPORTE_IVA=" & Replace(TxtSinIva, ",", ".") & "," & _
          "NIF='" & TxtSinNif & "'," & _
          "CRITERIOCAJA='" & txtCriterioCajaSin.text & "',"
          If ChkRecupera.Visible And ChkRecupera.value = 1 Then
              Sql = Sql & "RECHAZADA='N',"
              Cn.Execute "delete from FACTURAS_RECHAZADAS where IdFactura=" & IdFacturaSiniestro
             ElseIf ChkRecupera.Visible And ChkRecupera.value = 0 Then
                Sql = Sql & "RECHAZADA='S',"
            ElseIf Rechazar = True Then
                Sql = Sql & "RECHAZADA='S',"
            End If
    Sql = Sql & "FECHARECEPCION=" & IIf(TxtSinFecRecep.ValueIsNull, "NULL", "'" & TxtSinFecRecep & "'") & "," & _
          "TOTAL=" & Replace(TxtSinTot, ",", ".") & _
          " WHERE IDFACTURA=" & IdFacturaSiniestro
    Cn.Execute Sql
    Rechazar = False
    'If TxtSinAut <> TxtDetSinAut Then
        Cn.Execute "update detalles_siniestro set num_autorizacion='" & TxtSinAut & "' where idfactura=" & IdFacturaSiniestro
    'End If
    If ChkRecupera.Visible And ChkRecupera.value = 1 Then
        Rs.Open "select * from e_obje00 where idficha=" & IdFacturaSiniestro & " and idtbl=2", Cn, 3, 1
        Do While Not Rs.EOF
            Cn.Execute "update TIF set estado='T' where IDFACTURA=" & IdFacturaSiniestro & " AND TIPOFACTURA='S' "
            Rs2.Open "select * from tif where IDFACTURA=" & IdFacturaSiniestro & " AND TIPOFACTURA='S' ", Cn, 3, 1
            Do While Not Rs2.EOF
                Cn.Execute "update auxiliar" & IdUsuario & " set estado='T' where idfichero=" & Rs2!IDFICHERO
                Rs2.MoveNext
            Loop
            Rs2.Close
            'Rs.Close
            Rs.MoveNext
        Loop
        Rs.Close
        ChkRecupera.Visible = False
    ElseIf ChkRecupera.Visible And ChkRecupera.value = 0 Then
        Rs.Open "select * from e_obje00 where idficha=" & IdFacturaSiniestro & " and idtbl=2", Cn, 3, 1
        Do While Not Rs.EOF
            Cn.Execute "update TIF set estado='R' where IDFACTURA=" & IdFacturaSiniestro & " AND TIPOFACTURA='S' "
            Rs2.Open "select * from tif where IDFACTURA=" & IdFacturaSiniestro & " AND TIPOFACTURA='S' ", Cn, 3, 1
            Do While Not Rs2.EOF
                Cn.Execute "update auxiliar" & IdUsuario & " set estado='R' where idfichero=" & Rs2!IDFICHERO
                Rs2.MoveNext
            Loop
            Rs2.Close
            Rs.MoveNext
        Loop
        Rs.Close
    ElseIf LoRechazo = True Then
            Rs.Open "select * from e_obje00 where idficha=" & IdFacturaSiniestro & " and idtbl=2", Cn, 3, 1
        Do While Not Rs.EOF
            Cn.Execute "update TIF set estado='R' where IDFACTURA=" & IdFacturaSiniestro & " AND TIPOFACTURA='S' "
            Rs2.Open "select * from tif where IDFACTURA=" & IdFacturaSiniestro & " AND TIPOFACTURA='S' ", Cn, 3, 1
            Do While Not Rs2.EOF
                Cn.Execute "update auxiliar" & IdUsuario & " set estado='R' where idfichero=" & Rs2!IDFICHERO
                Rs2.MoveNext
            Loop
            Rs2.Close
            Rs.MoveNext
        Loop
        Rs.Close
    End If
    Rechazar = False
    AdoFicheros.Refresh
    OptTipo(1).value = True
    CmdBuscar_Click
LoRechazo = False
'Rechazar = False
End Sub

Private Sub ModifDetSin()
'*** Realizamos una modificación de Detalle de Siniestro ***
 Dim Sql            As String
 
   If TxtDetSinDto = "" Then TxtDetSinDto = 0
   If TxtDetSinMan = "" Then TxtDetSinMan = 0
   If TxtDetSinPie = "" Then TxtDetSinPie = 0
   If TxtDetSinRep = "" Then TxtDetSinRep = 0
   If TxtDetSinBase = "" Then TxtDetSinBase = 0
   If TxtDetSinHor = "" Then TxtDetSinHor = 0
   If TxtDetSinDtoMan = "" Then TxtDetSinDtoMan = 0
   If TxtDetSinNum = "" Then TxtDetSinNum = 0
   If TxtDetSinDtoPie = "" Then TxtDetSinDtoPie = 0
   
   ObjHerramientas.SubCambiarCaracter FrmFacturas, "'", "´"
  
   Sql = "UPDATE DETALLES_SINIESTRO SET " & _
          "NUM_AUTORIZACION='" & TxtDetSinAut & "'," & _
          "DTO=" & Replace(TxtDetSinDto, ",", ".") & "," & _
          "BASE=" & Replace(TxtDetSinBase, ",", ".") & "," & _
          "HORAS=" & Replace(TxtDetSinHor, ",", ".") & "," & _
          "MANO_OBRA=" & Replace(TxtDetSinMan, ",", ".") & "," & _
          "DTO_MANO_OBRA=" & Replace(TxtDetSinDtoMan, ",", ".") & "," & _
          "PIEZAS=" & Replace(TxtDetSinPie, ",", ".") & "," & _
          "DTO_PIEZAS=" & Replace(TxtDetSinDtoPie, ",", ".") & "," & _
          "NUM_PIEZAS=" & Replace(TxtDetSinNum, ",", ".") & "," & _
          "REPARACION=" & Replace(TxtDetSinRep, ",", ".") & _
          " WHERE IDDETALLE=" & AdoSiniestros.Recordset.Fields("IDDETALLE")
          
    Cn.Execute Sql
End Sub
Private Sub ModoReposoDetSin()
    CmdSinAlta.Enabled = False
    CmdSinBaja.Enabled = False
    CmdSinModificar.Enabled = False
    CmdSinAceptar.Enabled = True
    CmdSinCancelar.Enabled = True
    CmdMas.Enabled = True
    CmdDetSinAlta.Enabled = True
    FraDetSin.Enabled = False
    CmdDetSinBaja.Enabled = True
    CmdMaeEmpresas2.Enabled = True
    CmdSinApartar.Enabled = True
    CmdDetSinModificar.Enabled = True
    CmdDetSinAceptar.Enabled = False
    CmdDetSinCancelar.Enabled = False
    FraCabSin.Enabled = True
End Sub
Private Sub AltaDetSin()
'*** Realizamos un Alta de Detalle de Siniestro ***
 Dim Sql            As String
 
   If TxtDetSinDto = "" Then TxtDetSinDto = 0
   If TxtDetSinMan = "" Then TxtDetSinMan = 0
   If TxtDetSinPie = "" Then TxtDetSinPie = 0
   If TxtDetSinRep = "" Then TxtDetSinRep = 0
   If TxtDetSinBase = "" Then TxtDetSinBase = 0
   If TxtDetSinHor = "" Then TxtDetSinHor = 0
   If TxtDetSinDtoMan = "" Then TxtDetSinDtoMan = 0
   If TxtDetSinNum = "" Then TxtDetSinNum = 0
   If TxtDetSinDtoPie = "" Then TxtDetSinDtoPie = 0
   
    ObjHerramientas.SubCambiarCaracter FrmFacturas, "'", "´"
    'Do Until Bloquea("DETALLES_SINIESTRO", True)
    
    'Loop
    If IdFacturaSiniestro = -1 Then
        IdFacturaSiniestro = "-" & IdUsuario
    ElseIf IdFacturaSiniestro = "-" & IdUsuario Then
        IdFacturaSiniestro = "-" & IdUsuario
    Else
        IdFacturaSiniestro = IdFacturaSiniestro
    End If
    
    Sql = "INSERT INTO DETALLES_SINIESTRO (IDFACTURA,NUM_AUTORIZACION,COD_DESGLOSE,DESCRIPCION," & _
          "DTO,BASE,HORAS,MANO_OBRA,DTO_MANO_OBRA,PIEZAS,DTO_PIEZAS,REPARACION,NUM_PIEZAS) VALUES (" & _
          IdFacturaSiniestro & ",'" & _
          TxtDetSinAut & "',7335,'Siniestro'," & _
          Replace(TxtDetSinDto, ",", ".") & "," & Replace(TxtDetSinBase, ",", ".") & "," & _
          Replace(TxtDetSinHor, ",", ".") & "," & Replace(TxtDetSinMan, ",", ".") & "," & _
          Replace(TxtDetSinDtoMan, ",", ".") & "," & Replace(TxtDetSinPie, ",", ".") & "," & _
          Replace(TxtDetSinDtoPie, ",", ".") & "," & Replace(TxtDetSinRep, ",", ".") & "," & _
          Replace(TxtDetSinNum, ",", ".") & ")"
    Cn.Execute Sql
    'Bloquea "DETALLES_SINIESTRO", False
    
End Sub
Private Sub ModoEdicionDetSiniestro()
    CmdSinAlta.Enabled = False
    CmdSinBaja.Enabled = False
    CmdSinModificar.Enabled = False
    CmdSinAceptar.Enabled = False
    CmdSinCancelar.Enabled = False
    CmdDetSinAlta.Enabled = False
    CmdDetSinBaja.Enabled = False
    CmdMaeEmpresas2.Enabled = False
    FraDetSin.Enabled = True
    CmdMas.Enabled = False
    CmdSinApartar.Enabled = False
    CmdDetSinModificar.Enabled = False
    CmdDetSinAceptar.Enabled = True
    CmdDetSinCancelar.Enabled = True
    FraCabSin.Enabled = False
    ResulMO = ""
    ResulPZ = ""
End Sub

Private Sub AltaSiniestro()
'*** Registamos una Factura de Siniestro en la Base de Datos ***
 Dim Sql            As String
 Dim Descripcion    As String
 Dim IdNif          As Double
 Dim Rs As New ADODB.Recordset
        Descripcion = TxtSinDes
        If Descripcion = "" Then Descripcion = "Factura de Siniestro"
        If TxtSinDto = "" Then TxtSinDto = 0
        ObjHerramientas.SubCambiarCaracter FrmFacturas, "'", "´"
        Sql = "INSERT INTO FACTURAS_SINIESTRO (NUM_AUTORIZACION,FECHA,NUM_FACTURA," & _
              "DESCRIPCION,IVA,BASE,DTO,IMPORTE_IVA,TOTAL,RECHAZADA,FECHARECEPCION,NIF,CLAVE,IDUSUARIO,MATRICULA,CRITERIOCAJA) VALUES ('" & _
              TxtSinAut & "','" & TxtSinFec & "','" & _
              TxtSinNum & "','" & Descripcion & "'," & Replace(CmbSinIva.text, ",", ".") & _
              "," & Replace(TxtSinBase, ",", ".") & "," & Replace(TxtSinDto, ",", ".") & _
              "," & Replace(TxtSinIva, ",", ".") & "," & Replace(TxtSinTot, ",", ".") & ",'N'," & _
              IIf(TxtSinFecRecep.ValueIsNull, "Null", "'" & TxtSinFecRecep & "'") & ",'" & TxtSinNif & "','" & Clavex & "'," & IdUsuario & ",'" & TxtMatriculaSiniestro & "','" & txtCriterioCajaSin.text & "')"
'        Do Until Bloquea("FACTURAS_SINIESTRO", True)
        
'        Loop
        Cn.Execute Sql
        Rs.Open "select max(idfactura) from facturas_siniestro where num_autorizacion='" & TxtSinAut & "'", Cn, 3, 1
            IdFacturaSiniestro = Rs(0)
        Rs.Close
        Cn.Execute "update detalles_siniestro set idfactura=" & IdFacturaSiniestro & " where idfactura=-" & IdUsuario & " and num_autorizacion='" & TxtSinAut & "'"
        
        
'    Bloquea "FACTURAS_SINIESTRO", False
    Rs.Open "select count(*) from auxiliar" & IdUsuario & " where estado='I'", Cn, 3, 1
    If Rs(0) = 0 Then
        MsgBox "Todos los ficheros de esta carpeta han sido o estan siendo tratados y no queda ninguno por tratar", vbInformation, "No quedan Ficheros a tratar"
    End If
    Rs.Close
End Sub

Private Sub ACajasSiniestro()
'*** Volcamos la informacion de una Factura de Siniestro ***
On Error Resume Next
Dim Sql                 As String
Dim Rs                  As ADODB.Recordset
Dim Aux                 As Variant

    Sql = "SELECT * FROM FACTURAS_SINIESTRO WHERE IDFACTURA=" & AdoConsultas.Recordset.Fields("IDFACTURA")
    Set Rs = New ADODB.Recordset
    Rs.Open Sql, Cn, adOpenStatic, adLockReadOnly
    Aux = Rs.Fields("MATRICULA") & ""
    TxtMatriculaSiniestro = Aux

    Aux = Rs.Fields("NIF") & ""
    TxtSinNif = Aux
    Aux = Rs.Fields("FECHA") & ""
    TxtSinFec = Aux
    Aux = Rs.Fields("NUM_AUTORIZACION") & ""
    TxtSinAut = Aux
    Aux = Rs.Fields("NUM_FACTURA") & ""
    TxtSinNum = Aux
    Aux = Rs.Fields("BASE") & ""
    TxtSinBase = Aux
    Aux = Rs.Fields("TOTAL") & ""
    TxtSinTot = Aux
    Aux = Rs.Fields("IVA") & ""
    ObjHerramientas.SubBuscaConValor CmbSinIva, CStr(Aux)
    Aux = Rs.Fields("IMPORTE_IVA") & ""
    TxtSinIva = Aux
    Aux = Rs.Fields("IMPORTE_IVA") & ""
    TxtSinIva = Aux
    Aux = Rs.Fields("CRITERIOCAJA") & ""
    txtCriterioCajaSin = Aux
    Aux = Rs.Fields("DTO") & ""
    TxtSinDto = Aux
    Aux = Rs.Fields("DESCRIPCION") & ""
    TxtSinDes = Aux
    Aux = Rs.Fields("FECHARECEPCION") & ""
    TxtSinFecRecep = Aux
    Rs.Close
    Set Rs = Nothing
    CargaGrdSiniestro AdoConsultas.Recordset.Fields("IDFACTURA")
End Sub

Private Sub AdoSiniestros_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
    On Error Resume Next
    ACajasDetSin
End Sub

Private Sub ACajasDetSin()
    TxtDetSinAut = AdoSiniestros.Recordset.Fields("NUM_AUTORIZACION")
    TxtDetSinDto = AdoSiniestros.Recordset.Fields("DTO")
    TxtDetSinMan = AdoSiniestros.Recordset.Fields("MANO_OBRA")
    TxtDetSinPie = AdoSiniestros.Recordset.Fields("PIEZAS")
    TxtDetSinRep = AdoSiniestros.Recordset.Fields("REPARACION")
    TxtDetSinHor = AdoSiniestros.Recordset.Fields("HORAS")
    TxtDetSinDtoMan = AdoSiniestros.Recordset.Fields("DTO_MANO_OBRA")
    TxtDetSinDtoPie = AdoSiniestros.Recordset.Fields("DTO_PIEZAS")
    TxtDetSinBase = AdoSiniestros.Recordset.Fields("BASE")
    TxtDetSinNum = AdoSiniestros.Recordset.Fields("NUM_PIEZAS")
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    End
End Sub

Private Sub Form_Unload(Cancel As Integer)
    On Error Resume Next
     If Terminar Then
        Unload Me
     Else
        If MsgBox("¿Desea salir de la aplicación?", vbQuestion + vbYesNo, "Confirmación de término de sesión") = vbYes Then
            Cn.Execute "drop table auxiliar" & IdUsuario
            'Cn.Execute "DELETE FROM AUXILIAR WHERE IDUSUARIO=" & IdUsuario
            Cn.Close
            Set Cn = Nothing
            Set ObjHerramientas = Nothing
            End
        Else
            Cancel = -1
        End If
     End If
    Set ObjHerramientas = Nothing
End Sub



Private Sub GrdConsultas_DblClick()
    Modifica = True
    CmdVerConsulta_Click
End Sub

Private Sub GrdConsultas_FetchRowStyle(ByVal Split As Integer, bookmark As Variant, ByVal RowStyle As TrueOleDBGrid80.StyleDisp)
Dim Rs As ADODB.Recordset
    Set Rs = AdoConsultas.Recordset.Clone
    Rs.bookmark = bookmark
    If Rs!Rechazada = "S" Then
        RowStyle = GrdConsultas.Styles("Rojo")
    Else
        RowStyle = GrdConsultas.Styles("Normal")
    End If
    Set Rs = Nothing
End Sub

Private Sub GrdConsultas_HeadClick(ByVal ColIndex As Integer)
    On Error Resume Next
    AdoConsultas.Recordset.Sort = GrdConsultas.Columns(ColIndex).DataField
End Sub

Private Sub GrdFicheros_FetchRowStyle(ByVal Split As Integer, bookmark As Variant, ByVal RowStyle As TrueOleDBGrid80.StyleDisp)
Dim Rs As ADODB.Recordset

    Set Rs = AdoFicheros.Recordset.Clone
    Rs.bookmark = bookmark
    Select Case Rs!Estado
        Case "I"
            RowStyle = GrdFicheros.Styles("Normal")
        Case "T"
            RowStyle = GrdFicheros.Styles("EnAzul")
        Case "R"
            RowStyle = GrdFicheros.Styles("EnRojo")
    End Select
End Sub

Private Sub GrdFicheros_LostFocus()
    On Error Resume Next
    AdoFicheros.Recordset.Update
End Sub

Private Sub Label43_Click()
    FraCondEco.Visible = False
End Sub

Private Sub TabFacturas_Click(PreviousTab As Integer)
 Dim Sql            As String
 Dim IdNif          As Double
 
   OptTipo(0).value = (TabAnt = 0)
   Select Case TabFacturas.Tab
    Case 2
        'CmdBuscar_Click
        TxtConNif.SetFocus
   End Select
   TabAnt = TabFacturas.Tab
End Sub

Private Function CalculaTotalSiniestro() As Double
 Dim Sql            As String
 Dim Rs             As ADODB.Recordset
 Dim Mo             As Double
 Dim DtoMo          As Double
 Dim DtoPiezas      As Double
 Dim Piezas         As Double
 Dim Reparacion     As Double
 Dim Resultado      As Double
 Dim ValorLinea     As Double
    'Inicializamos las variables de los importes de la Factura
    Mo = 0
    Piezas = 0
    Reparacion = 0
    
    'Recorremos los detalles de Factura calculando los diferentes valores
    Sql = "SELECT * FROM DETALLES_SINIESTRO WHERE IDFACTURA=" & IdFacturaSiniestro
    Set Rs = New ADODB.Recordset
    Rs.Open Sql, Cn, adOpenStatic, adLockReadOnly
    While Not Rs.EOF
        'Acumulamos el importe de la Mano de Obra
        DtoMo = Rs.Fields("DTO_MANO_OBRA")
        If DtoMo <> 0 Then
            DtoMo = DtoMo / 100
            ValorLinea = CDbl(Rs.Fields("MANO_OBRA") * Rs.Fields("HORAS")) * (1 - DtoMo)
            Mo = Mo + ValorLinea
        Else
            Mo = Mo + CDbl(Rs.Fields("MANO_OBRA") * Rs.Fields("HORAS"))
        End If
        Mo = format(Mo, "#0.00")
        'Acumulamos el importe de las Piezas
        DtoPiezas = Rs.Fields("DTO_PIEZAS")
        If DtoPiezas <> 0 Then
            DtoPiezas = DtoPiezas / 100
            ValorLinea = CDbl(Rs.Fields("PIEZAS") * Rs.Fields("NUM_PIEZAS")) * (1 - DtoPiezas)
            Piezas = Piezas + ValorLinea
        Else
            Piezas = Piezas + CDbl(Rs.Fields("PIEZAS") * Val(Rs.Fields("NUM_PIEZAS") & ""))
        End If
        Piezas = format(Piezas, "#0.00")
        'Acumulamos el importe de Reparación
        Reparacion = Reparacion + CDbl(Rs.Fields("REPARACION"))
        Reparacion = format(Reparacion, "#0.00")
        Rs.MoveNext
    Wend
    Rs.Close
    Set Rs = Nothing
    Resultado = Mo + Piezas + Reparacion
    Resultado = format(Resultado, "#0.00")
    CalculaTotalSiniestro = Resultado
End Function

'*********** Esta funcion no se usa porque el cliente cambio las especificaciones ***********************************
Private Function DescuentosExcluyentes() As Boolean
'*** Si la factura tiene descuento en Detalles y en Cabecera es ERRONEA  y devolvemos True ***
 Dim Sql                As String
 Dim RsDetalles         As ADODB.Recordset
 Dim DtoCabecera        As Long
 Dim DtoDetalles        As Long
 
    DtoDetalles = 0
    
    Sql = "SELECT * FROM DETALLES_SINIESTRO WHERE IDFACTURA=" & IdFacturaSiniestro
    Set RsDetalles = New ADODB.Recordset
    RsDetalles.Open Sql, Cn, adOpenStatic, adLockReadOnly
    While Not RsDetalles.EOF
        DtoDetalles = DtoDetalles + RsDetalles.Fields("DTO")
        RsDetalles.MoveNext
    Wend
    RsDetalles.Close
    Set RsDetalles = Nothing
    If TxtSinDto = "" Then
        DtoCabecera = 0
    Else
        DtoCabecera = TxtSinDto
    End If
    If DtoCabecera <> 0 And DtoDetalles <> 0 Then DescuentosExcluyentes = True
End Function
'*******************************************************************************************************************

'****************************************************************************************
'****************************************************************************************
'**********                FUNCIONES PARA APARTAR LAS FACTURAS                  *********
'****************************************************************************************
'****************************************************************************************

Public Sub ApartarMantenimiento(IdMotivo As Long)

 Dim Sql            As String
 Dim Dto            As Integer
 Dim Descripcion    As String
 Dim Nif            As Double
 Dim Iva            As Double
 Dim Rs As New ADODB.Recordset
    '1.- Guardamos la Cabecera de Factura con el campo rechazada='S'

        If IdFacturaMantenimiento = -1 Then
          IdFacturaMantenimiento = "-" & IdUsuario
        ElseIf IdFacturaMantenimiento = "-" & IdUsuario Then
          IdFacturaMantenimiento = "-" & IdUsuario
        Else
          IdFacturaMantenimiento = IdFacturaMantenimiento
          Modi = True
        End If
        
        
        If TxtFacBase = "" Then TxtFacBase = 0
        If TxtFacTotal = "" Then TxtFacTotal = 0
        If TxtFacIva = "" Then TxtFacIva = 0
        Dto = 0
        Descripcion = TxtFacDescripcion
        If Descripcion = "" Then Descripcion = "Factura de Mantenimiento"
        
        If CmbIva.ListIndex = -1 Then
            Iva = 0
        Else
            Iva = CmbIva.List(CmbIva.ListIndex)
        End If
        
        ObjHerramientas.SubCambiarCaracter FrmFacturas, "'", "´"
        Sql = "DELETE FROM FACTURAS_RECHAZADAS WHERE TIPO='MANTENIMIENTO' AND IDFACTURA=" & IdFacturaMantenimiento
        Cn.Execute Sql
'        Sql = "DELETE FROM FACTURAS_MANTENIMIENTO WHERE IDFACTURA=" & IdFacturaMantenimiento
'        Cn.Execute Sql
        If Modi = False Then
            Sql = "INSERT INTO FACTURAS_MANTENIMIENTO (NUM_AUTORIZACION,FECHA,NUM_FACTURA," & _
                  "DESCRIPCION,IVA,BASE,DTO,IMPORTE_IVA,TOTAL,RECHAZADA,NIF,CLAVE,IDUSUARIO,FECHARECEPCION,MATRICULA,CRITERIOCAJA) VALUES ('" & _
                  TxtFacAutorizacion & "','" & TxtFecFac & "','" & _
                  TxtFacNumero & "','" & Descripcion & "'," & Iva & _
                  "," & Replace(TxtFacBase, ",", ".") & "," & Dto & "," & Replace(TxtFacIva, ",", ".") & "," & _
                  Replace(TxtFacTotal, ",", ".") & ",'S','" & TxtNif & "','" & Clavex & "'," & IdUsuario & ",'" & TxtManFecRecep & "','" & TxtMatricula & "','" & txtCriterioCaja.text & "')"
            
            Cn.Execute Sql
            Rs.Open "select max(idfactura) from facturas_mantenimiento where num_autorizacion='" & TxtFacAutorizacion & "'", Cn, 3, 1
                IdFacturaMantenimiento = Rs(0)
            Rs.Close
            Cn.Execute "update detalles_mantenimiento set idfactura =" & IdFacturaMantenimiento & " where idfactura=-" & IdUsuario & " and num_autorizacion='" & TxtFacAutorizacion & "'"
        Else
            Cn.Execute "update facturas_mantenimiento set rechazada='S' where idfactura=" & IdFacturaMantenimiento
            
            Sql = "UPDATE facturas_mantenimiento SET " & _
                  "MATRICULA='" & TxtMatricula & "'," & _
                  "NUM_AUTORIZACION='" & TxtFacAutorizacion & "'," & _
                  "FECHA='" & TxtFecFac & "'," & _
                  "NUM_FACTURA='" & TxtFacNumero & "'," & _
                  "DESCRIPCION='" & TxtFacDescripcion & "'," & _
                  "IVA=" & Replace(CmbIva.List(CmbIva.ListIndex), ",", ".") & "," & _
                  "BASE=" & Replace(TxtFacBase, ",", ".") & "," & _
                  "IMPORTE_IVA=" & Replace(TxtFacIva, ",", ".") & "," & _
                  "NIF='" & TxtNif & "'," & _
                  "CRITERIOCAJA='" & txtCriterioCaja.text & "',"
            Sql = Sql & "FECHARECEPCION=" & IIf(TxtManFecRecep.ValueIsNull, "NULL", "'" & TxtManFecRecep & "'") & "," & _
                  "TOTAL=" & Replace(TxtFacTotal, ",", ".") & _
                  " WHERE IDFACTURA=" & IdFacturaMantenimiento
            Cn.Execute Sql
            
            
        End If
    
    If ChkRecMan.Visible And ChkRecMan.value = 1 Then
            Cn.Execute "update TIF set estado='T' where IDFACTURA=" & IdFacturaMantenimiento & " AND TIPOFACTURA='M'"
            Rs.Open "select * from tif where IDFACTURA=" & IdFacturaMantenimiento & " AND TIPOFACTURA='M' ", Cn, 3, 1
            Do While Not Rs.EOF
                Cn.Execute "update auxiliar" & IdUsuario & " set estado='T' where idfichero=" & Rs!IDFICHERO
                Rs.MoveNext
            Loop
            Rs.Close
    ElseIf ChkRecMan.Visible And ChkRecMan.value = 0 Then
            Cn.Execute "update TIF set estado='R' where IDFACTURA=" & IdFacturaMantenimiento & " AND TIPOFACTURA='M' "
            Rs.Open "select * from tif where IDFACTURA=" & IdFacturaMantenimiento & " AND TIPOFACTURA='M' ", Cn, 3, 1
            Do While Not Rs.EOF
                Cn.Execute "update auxiliar" & IdUsuario & " set estado='R' where idfichero=" & Rs!IDFICHERO
                Rs.MoveNext
            Loop
            Rs.Close
    ElseIf Rechazar = True Then
            Cn.Execute "update TIF set estado='R' where IDFACTURA=" & IdFacturaMantenimiento & " AND TIPOFACTURA='M' "
            Rs.Open "select * from tif where IDFACTURA=" & IdFacturaMantenimiento & " AND TIPOFACTURA='M' ", Cn, 3, 1
            Do While Not Rs.EOF
                Cn.Execute "update auxiliar" & IdUsuario & " set estado='R' where idfichero=" & Rs!IDFICHERO
                Rs.MoveNext
            Loop
            Rs.Close
    End If
    Rechazar = False
    
    '2.- Creamos el registro correspondiente en la tabla "FACTURAS_RECHAZADAS"
        Sql = "INSERT INTO FACTURAS_RECHAZADAS (IDFACTURA,TIPO,IDMOTIVO) VALUES (" & _
            IdFacturaMantenimiento & ",'MANTENIMIENTO'," & IdMotivo & ")"
            Cn.Execute Sql
    '3.- Marcamos la factura como "R" en "FICHEROS"
'        IdRuta = DameIdRuta
        'rs.Open "select * from auxiliar where idruta=" & IdRuta & " and elige=" & 1, Cn, 3, 1
'        Rs.Open "select * from e_obje00 where idficha=" & IdFacturaMantenimiento, Cn, 3, 1
'        Do While Not Rs.EOF
'            Sql = "UPDATE FICHEROS SET ESTADO='R' WHERE IDRUTA=" & IdRuta & " AND idobj=" & Rs.Fields("idobj")
'            'Sql = "UPDATE FICHEROS SET ESTADO='R' WHERE IDRUTA=" & IdRuta & " AND LISTINDEX=" & rs.Fields("LISTINDEX")
'            Cn.Execute Sql
'            Cn.Execute "UPDATE AUXILIAR SET ESTADO='R' WHERE IDRUTA=" & IdRuta & " AND idobj=" & Rs.Fields("idobj")
'            Rs.MoveNext
'        Loop
'        Rs.Close
        
    '4.- Pasamos al siguiente del File1
'    File1.ListIndex = DameListIndex(DameIdRuta)
'    If File1.ListIndex = -1 Then
        'No quedan Ficheros a Tratar en la Carpeta
'        MsgBox "Todos los ficheros de esta carpeta han sido o estan siendo tratados y no queda ninguno por tratar", vbInformation, "No quedan Ficheros a tratar"
'    End If
    '5.- Ponemos la variable Id a -1
    Dim Rs2 As New ADODB.Recordset
    Dim R As New ADODB.Recordset
    
    AdoFicheros.Refresh
    R.Open "select max(id) from auxiliar" & IdUsuario & " where estado<>'I'", Cn, 3, 1
        On Error Resume Next
        AdoFicheros.Recordset.Move R(0), 0
    R.Close
    
    IdFactura = IdFacturaMantenimiento
    IdFacturaMantenimiento = -1
End Sub

Public Sub ApartarSiniestro(IdMotivo As Long)

 Dim Rs As ADODB.Recordset
 Dim Sql            As String
 Dim Descripcion    As String
 Dim Nif            As String
 Dim Iva            As Double
 Dim IPag As Double
 Dim I As Double
 Dim Archivo As String
 Dim Rs9 As New ADODB.Recordset
    '1.- Guardamos la Cabecera de Factura con el campo rechazada='S'
  
  If IdFacturaSiniestro = -1 Then
    IdFacturaSiniestro = "-" & IdUsuario
  ElseIf IdFacturaSiniestro = "-" & IdUsuario Then
    IdFacturaSiniestro = "-" & IdUsuario
  Else
    IdFacturaSiniestro = IdFacturaSiniestro
    Modi = True
  End If
  
  
        Descripcion = TxtSinDes
        If Descripcion = "" Then Descripcion = "Factura de Siniestro"
        If TxtSinDto = "" Then TxtSinDto = 0
        If TxtSinBase = "" Then TxtSinBase = 0
        If TxtSinTot = "" Then TxtSinTot = 0
        If TxtSinIva = "" Then TxtSinIva = 0
        If CmbSinIva.ListIndex = -1 Then
            Iva = 0
        Else
            Iva = CmbSinIva.List(CmbSinIva.ListIndex)
        End If
        Cn.Execute "delete from facturas_rechazadas where idfactura=" & IdFacturaSiniestro
        Set Rs = New ADODB.Recordset
        Rs.Open "select * from FACTURAS_SINIESTRO  WHERE IDFACTURA=" & IdFacturaSiniestro, Cn, 3, 1
        If Rs.EOF Then
        
             ObjHerramientas.SubCambiarCaracter FrmFacturas, "'", "´"
            
             Sql = "INSERT INTO FACTURAS_SINIESTRO (NUM_AUTORIZACION,FECHA,NUM_FACTURA," & _
                   "DESCRIPCION,IVA,BASE,DTO,IMPORTE_IVA,TOTAL,RECHAZADA,NIF,clave,fecharecepcion,IDUSUARIO,MATRICULA,CRITERIOCAJA) VALUES ('" & _
                   TxtSinAut & "','" & TxtSinFec & "','" & _
                   TxtSinNum & "','" & Descripcion & "'," & Iva & _
                   "," & Replace(TxtSinBase, ",", ".") & "," & Replace(TxtSinDto, ",", ".") & "," & Replace(TxtSinIva, ",", ".") & "," & Replace(TxtSinTot, ",", ".") & _
                   ",'S','" & TxtSinNif & "','" & Clavex & "','" & IIf(TxtSinFecRecep.ValueIsNull, Date, TxtSinFecRecep.value) & "'," & IdUsuario & ",'" & TxtMatriculaSiniestro & "','" & txtCriterioCajaSin.text & "')"
             Dim Rg As Double
             On Error Resume Next
             Cn.Execute Sql, Rg
             Rs9.Open "select max(idfactura) from facturas_siniestro where num_autorizacion='" & TxtSinAut & "'", Cn, 3, 1
                IdFacturaSiniestro = Rs9(0)
             Rs9.Close
            Cn.Execute "update detalles_siniestro set idfactura=" & IdFacturaSiniestro & " where idfactura= -" & IdUsuario
        Else
        
            Cn.Execute "UPDATE FACTURAS_SINIESTRO SET RECHAZADA ='S' WHERE IDFACTURA=" & IdFacturaSiniestro


            Sql = "UPDATE FACTURAS_SINIESTRO SET " & _
                  "MATRICULA='" & TxtMatriculaSiniestro & "'," & _
                  "NUM_AUTORIZACION='" & TxtSinAut & "'," & _
                  "FECHA='" & TxtSinFec & "'," & _
                  "NUM_FACTURA='" & TxtSinNum & "'," & _
                  "DESCRIPCION='" & Descripcion & "'," & _
                  "DTO=" & Replace(TxtSinDto, ",", ".") & "," & _
                  "IVA=" & Replace(CmbSinIva.List(CmbSinIva.ListIndex), ",", ".") & "," & _
                  "BASE=" & Replace(TxtSinBase, ",", ".") & "," & _
                  "IMPORTE_IVA=" & Replace(TxtSinIva, ",", ".") & "," & _
                  "NIF='" & TxtSinNif & "'," & _
                  "CRITERIOCAJA='" & txtCriterioCajaSin.text & "',"
            Sql = Sql & "FECHARECEPCION=" & IIf(TxtSinFecRecep.ValueIsNull, "NULL", "'" & TxtSinFecRecep & "'") & "," & _
                  "TOTAL=" & Replace(TxtSinTot, ",", ".") & _
                  " WHERE IDFACTURA=" & IdFacturaSiniestro
            Cn.Execute Sql



'            If rs!Rechazada = "N" Then
'
'                'IDOC.BorrarUD "VOL_RECHA_SIN", IdFacturaSiniestro, 1, ipag
'                IPag = IDOC.PaginasUD("VOL_SINIESTROS", IdFacturaSiniestro)
'                For i = 1 To IPag
'                  Archivo = IDOC.ImagenObjeto("VOL_SINIESTROS", IdFacturaSiniestro, i)
'                  IDOC.IndexarIDOC "VOL_RECHA_SIN", IdFacturaSiniestro, 3, Archivo, "", ""
'                Next
'                IDOC.BorrarUD "VOL_SINIESTROS", IdFacturaSiniestro, 1, IPag
'            End If
        End If
        Rs.Close
        Set Rs = Nothing
    '2.- Creamos el registro correspondiente en la tabla "FACTURAS_RECHAZADAS"
      Sql = "INSERT INTO FACTURAS_RECHAZADAS (IDFACTURA,TIPO,IDMOTIVO) VALUES (" & _
            IdFacturaSiniestro & ",'SINIESTRO'," & IdMotivo & ")"
            Cn.Execute Sql
    '3.- Marcamos la factura como "R" en "FICHEROS"
        'IdRuta = DameIdRuta
        Set Rs = New ADODB.Recordset
        'Rs.Open "SELECT * FROM E_OBJE00 WHERE IDFICHA=" & IdFacturaSiniestro, Cn, 3, 1
        'Do While Not Rs.EOF
'            Sql = "UPDATE tif SET ESTADO='R' WHERE idfactura=" & IdFacturaSiniestro & " AND tipofactura='S'"
'            Cn.Execute Sql
'            Rs.Open "select * from tif where idfactura =" & IdFacturaSiniestro & " AND tipofactura='S'", Cn, 3, 1
'            Do While Not Rs.EOF
'                Cn.Execute "UPDATE AUXILIAR" & IdUsuario & " SET ESTADO='R' WHERE IDFICHERO=" & Rs!IDFICHERO
'                Rs.MoveNext
'            Loop
'            Rs.Close
        '    Rs.MoveNext
        'Loop
        'Rs.Close
    '4.- Pasamos al siguiente del File1
'    Rs.Open "SELECT COUNT (*) FROM FICHEROS WHERE ESTADO='I'", Cn, 3, 1
'        If Rs(0) = 0 Then
'            MsgBox "Todos los ficheros de esta carpeta han sido o estan siendo tratados y no queda ninguno por tratar", vbInformation, "No quedan Ficheros a tratar"
'        End If
'    Rs.Close
'        File1.ListIndex = DameListIndex(DameIdRuta)
'        If File1.ListIndex = -1 Then
'            'No quedan Ficheros a Tratar en la Carpeta
'            MsgBox "Todos los ficheros de esta carpeta han sido o estan siendo tratados y no queda ninguno por tratar", vbInformation, "No quedan Ficheros a tratar"
'        End If
    '5.- Ponemos la variable Id a -1
     IdFactura = IdFacturaSiniestro
     IdFacturaSiniestro = -1
     
End Sub

Private Sub TxtConNif_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then CmdBuscar_Click
    TxtConNif.text = UCase(TxtConNif.text)
End Sub

Private Sub TxtConNum_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then CmdBuscar_Click
End Sub



Private Sub txtCriterioCaja_KeyUp(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        If txtCriterioCaja.text = "S" Or txtCriterioCaja.text = "N" Then
            SendKeys Chr(9)
        End If
    End If
    If KeyCode = 78 Or KeyCode = 83 Then
        txtCriterioCaja = UCase(Chr(KeyCode))
         SendKeys Chr(9)
    End If
End Sub

Private Sub txtCriterioCaja_LostFocus()
        If Not (txtCriterioCaja.text = "S" Or txtCriterioCaja.text = "N") Then
            txtCriterioCaja.SetFocus
        End If
End Sub

Private Sub txtCriterioCajaSin_KeyUp(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        If txtCriterioCajaSin.text = "S" Or txtCriterioCajaSin.text = "N" Then
            SendKeys Chr(9)
        End If
    End If
    If KeyCode = 78 Or KeyCode = 83 Then
        txtCriterioCajaSin = UCase(Chr(KeyCode))
         SendKeys Chr(9)
    End If
End Sub

Private Sub txtCriterioCajaSin_LostFocus()
        If Not (txtCriterioCajaSin.text = "S" Or txtCriterioCajaSin.text = "N") Then
            txtCriterioCajaSin.SetFocus
        End If
End Sub

Private Sub TxtDetBase_GotFocus()
    SeleccionarTxt TxtDetBase
End Sub

Private Sub TxtDetBase_KeyUp(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        CmdDetAceptar.SetFocus
    End If
    
End Sub

Private Sub TxtDetBase_LostFocus()
    TxtDetBase = ResuelvoTxt(TxtDetBase.text)
    TxtForm TxtDetBase
End Sub
Function ResuelvoTxt(X As String) As Double
 Dim Sc As ScriptControl
    Set Sc = New ScriptControl
Dim I As Integer
Dim ia As Integer

    For I = Len(X) To 1 Step -1
        ia = Asc(Mid(X, I, 1))
        If ia < 48 Or ia > 57 Then
            X = left(X, Len(X) - 1)
        Else
            Exit For
        End If
    Next
        
    Sc.Language = "VBScript"
    On Error Resume Next
    If Err.Number = 1002 Then
    Else
        ResuelvoTxt = Val(Replace(Sc.Eval(Replace(X, ",", ".")), ",", "."))
    End If
    Set Sc = Nothing
    
End Function
Private Sub TxtDetSinAut_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        SendKeys Chr(9)
    End If
End Sub

Private Sub TxtDetSinBase_GotFocus()
    SeleccionarTxt TxtDetSinBase
End Sub

Private Sub TxtDetSinBase_KeyDown(KeyCode As Integer, Shift As Integer)
    On Error Resume Next
    If KeyCode = 13 Then
        SendKeys Chr(9)
    End If
End Sub

Private Sub TxtDetSinBase_LostFocus()
    On Error Resume Next
    TxtForm TxtDetSinBase
End Sub

Private Sub TxtDetSinDto_GotFocus()
    SeleccionarTxt TxtDetSinDto
End Sub

Private Sub TxtDetSinDto_KeyDown(KeyCode As Integer, Shift As Integer)
    On Error Resume Next
    If KeyCode = 13 Then
        SendKeys Chr(9)
    End If
End Sub

Private Sub TxtDetSinDto_LostFocus()
    On Error Resume Next
    TxtForm TxtDetSinDto
End Sub

Private Sub TxtDetSinDtoMan_GotFocus()
     On Error Resume Next
     SeleccionarTxt TxtDetSinDtoMan
End Sub
Private Sub TxtDetSinDtoMan_KeyDown(KeyCode As Integer, Shift As Integer)
    On Error Resume Next
    If KeyCode = 13 Then
        SendKeys Chr(9)
    End If
End Sub

Private Sub TxtDetSinDtoMan_LostFocus()
    On Error Resume Next
    TxtForm TxtDetSinDtoMan
    ResulMO = Vv(TxtDetSinMan) * Vv(TxtDetSinHor) * (1 - Vv(TxtDetSinDtoMan) / 100)
End Sub

Private Sub TxtDetSinDtoPie_GotFocus()
    SeleccionarTxt TxtDetSinDtoPie
End Sub

Private Sub TxtDetSinDtoPie_KeyDown(KeyCode As Integer, Shift As Integer)
    On Error Resume Next
    If KeyCode = 13 Then
        SendKeys Chr(9)
    End If
End Sub

Private Sub TxtDetSinDtoPie_LostFocus()
    On Error Resume Next
    TxtForm TxtDetSinDtoPie
    ResulPZ = Vv(TxtDetSinPie) * Vv(TxtDetSinNum) * (1 - Vv(TxtDetSinDtoPie) / 100)
End Sub

Private Sub TxtDetSinHor_GotFocus()
    On Error Resume Next
    SeleccionarTxt TxtDetSinHor
End Sub
Private Sub TxtDetSinHor_KeyDown(KeyCode As Integer, Shift As Integer)
    On Error Resume Next
    If KeyCode = 13 Then
        SendKeys Chr(9)
    End If
End Sub

Private Sub TxtDetSinHor_LostFocus()
    On Error Resume Next
    TxtDetSinHor = ResuelvoTxt(TxtDetSinHor.text)
    TxtForm TxtDetSinHor
Dim I As Integer
    I = Vv(TxtDetSinHor) + Vv(TxtDetSinMan) + Vv(TxtDetSinDtoMan)
    If I > 0 Then
        TxtDetSinBase.SetFocus
    End If
    ResulMO = Vv(TxtDetSinMan) * Vv(TxtDetSinHor) * (1 - Vv(TxtDetSinDtoMan) / 100)
End Sub
Private Function Vv(Valor As String) As Double
    Vv = Val(Replace(Valor, ",", "."))
End Function
Private Sub TxtDetSinMan_GotFocus()
    SeleccionarTxt TxtDetSinMan
End Sub

Private Sub TxtDetSinMan_KeyDown(KeyCode As Integer, Shift As Integer)
    On Error Resume Next
    If KeyCode = 13 Then
        SendKeys Chr(9)
    End If
End Sub

Private Sub TxtDetSinMan_LostFocus()
    On Error Resume Next
    TxtDetSinMan = ResuelvoTxt(TxtDetSinMan.text)
    TxtForm TxtDetSinMan
    ResulMO = Vv(TxtDetSinMan) * Vv(TxtDetSinHor) * (1 - Vv(TxtDetSinDtoMan) / 100)
    
End Sub

Private Sub TxtDetSinNum_GotFocus()
    SeleccionarTxt TxtDetSinNum
End Sub
Private Sub TxtDetSinNum_KeyDown(KeyCode As Integer, Shift As Integer)
    On Error Resume Next
    If KeyCode = 13 Then
        SendKeys Chr(9)
    End If
End Sub

Private Sub TxtDetSinNum_LostFocus()
    On Error Resume Next
    TxtForm TxtDetSinNum
Dim I As Integer
    I = Vv(TxtDetSinNum) + Vv(TxtDetSinPie) + Vv(TxtDetSinDtoPie)
    If I > 0 Then
        TxtDetSinBase.SetFocus
    End If
    ResulPZ = Vv(TxtDetSinPie) * Vv(TxtDetSinNum) * (1 - Vv(TxtDetSinDtoPie) / 100)
End Sub


Private Sub TxtDetSinPie_GotFocus()
    On Error Resume Next
    SeleccionarTxt TxtDetSinPie
End Sub
Private Sub TxtDetSinPie_KeyDown(KeyCode As Integer, Shift As Integer)
    On Error Resume Next
    If KeyCode = 13 Then
        SendKeys Chr(9)
    End If
End Sub

Private Sub TxtDetSinPie_LostFocus()
    On Error Resume Next
    TxtDetSinPie = ResuelvoTxt(TxtDetSinPie.text)
    TxtForm TxtDetSinPie
    ResulPZ = Vv(TxtDetSinPie) * Vv(TxtDetSinNum) * (1 - Vv(TxtDetSinDtoPie) / 100)
End Sub

Private Sub TxtDetSinRep_GotFocus()
    On Error Resume Next
    SeleccionarTxt TxtDetSinRep
End Sub

Private Sub TxtDetSinRep_KeyDown(KeyCode As Integer, Shift As Integer)
    On Error Resume Next
    If KeyCode = 13 Then
        SendKeys Chr(9)
    End If
End Sub

Private Sub TxtDetSinRep_LostFocus()
    On Error Resume Next
    TxtDetSinRep = ResuelvoTxt(TxtDetSinRep.text)
    TxtForm TxtDetSinRep
    If Vv(TxtDetSinRep) > 0 Then
        TxtDetSinBase = TxtDetSinRep
        CmdDetSinAceptar.SetFocus
    End If
End Sub

Private Sub SeleccionarTDBNUmber(txt As TDBNumber)
 On Error Resume Next
    txt.SelStart = 0
    txt.SelLength = Len(txt) + 3
End Sub
Private Sub SeleccionarTxt(txt As TextBox)
 On Error Resume Next
    txt.SelStart = 0
    txt.SelLength = Len(txt) + 3
End Sub
Private Sub TxtForm(txt As TextBox)
    On Error Resume Next
    txt.text = format(Val(Replace(txt.text, ",", ".")), "#0.00")
End Sub

Private Sub TxtFacAutorizacion_Change()
    Dim I As Double
    TxtFacAutorizacion.text = UCase(TxtFacAutorizacion.text)
    I = Len(TxtFacAutorizacion.text)
    TxtFacAutorizacion.SelStart = I

End Sub

Private Sub TxtFacAutorizacion_LostFocus()
Dim j As String
Dim Rs As New ADODB.Recordset
    If TxtFecFac > Date Then
        Exit Sub
    End If
    If TxtFacAutorizacion = "" Then
        Exit Sub
    End If
'    If Len(TxtFacAutorizacion.Text) > 8 Then
'        MsgBox "El Número de Autorizacion no puede llevar más de 8 dígitos. Por favor verifique sus datos"
'        TxtFacAutorizacion.SetFocus
'        Exit Sub
'    End If
    
    If Len(TxtFacAutorizacion.text) <> 8 Then
        MsgBox "La autorizacion no tiene 8 digitos"
        TxtDetAutorizacion = TxtFacAutorizacion
        Exit Sub
    End If
    If TxtFacAutorizacion.text <> format(Trim(Str(Val(TxtFacAutorizacion.text))), "00000000") Then
        MsgBox "La autorizacion no tiene puede llevar letras"
    End If
    If TxtFacAutorizacion <> TxtDetAutorizacion Then
        TxtDetAutorizacion = TxtFacAutorizacion
    End If
    Rs.Open "select count(*) from facturas_mantenimiento where NUM_AUTORIZACION='" & TxtFacAutorizacion & "' and clave='" & Clavex & "'", Cn, 3, 1
    If Rs(0) > 0 Then
        MsgBox ("El número de autorizacion " & TxtFacAutorizacion & " ya existe para la clave en la que esta trabajando")
    End If
    Rs.Close
    
End Sub

Private Sub TxtFacBase_GotFocus()
    SeleccionarTxt TxtFacBase
End Sub

Private Sub TxtFacBase_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        SendKeys Chr(9)
    End If
End Sub

Private Sub TxtFacBase_LostFocus()
    TxtFacBase = ResuelvoTxt(TxtFacBase.text)
    TxtForm TxtFacBase
End Sub

Private Sub TxtFacDescripcion_Change()
    Dim I As Double
    TxtFacDescripcion.text = UCase(TxtFacDescripcion.text)
    I = Len(TxtFacDescripcion.text)
    TxtFacDescripcion.SelStart = I

End Sub

Private Sub TxtFacDescripcion_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys Chr(9)
End Sub

Private Sub TxtFacNumero_Change()
    Dim I As Double
    TxtFacNumero.text = UCase(TxtFacNumero.text)
    I = Len(TxtFacNumero.text)
    TxtFacNumero.SelStart = I

End Sub

Private Sub TxtFactotal_GotFocus()
    SeleccionarTxt TxtFacTotal
End Sub

Private Sub TxtFactotal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
            SendKeys Chr(9)
    End If
End Sub

Private Sub TxtFactotal_LostFocus()
    TxtForm TxtFacTotal
Dim stot As Double
    'stot = Int(Vv(TxtFacBase) * (100 + Val(CmbIva.text)) + 0.5) / 100
    stot = (Vv(TxtFacBase) * (100 + Vv(CmbIva.text))) / 100
    stot = Round(stot, 2)
    If Abs(stot - Vv(TxtFacTotal)) >= 1 Then
        If MsgBox("Está mal el total, debería ser " & format(stot, "#0.00") & vbCr & "Si acepta se corregirá el valor", 1) = vbOK Then    '
            SeleccionarTxt TxtFacTotal
           TxtFacTotal.SetFocus
'            TxtFacTotal = stot
'            TxtForm TxtFacTotal
        End If
    End If
End Sub
Private Sub TxtFaciva_GotFocus()
    SeleccionarTxt TxtFacIva
End Sub

Private Sub TxtFaciva_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        advertido = False
        If ValidarTxtFaciva Then SendKeys Chr(9)
    End If
End Sub

Private Sub TxtFaciva_LostFocus()
    TxtForm TxtFacIva
    ValidarTxtFaciva
End Sub

Private Function ValidarTxtFaciva() As Boolean
    
    
Dim stot As Double

    ValidarTxtFaciva = False
    'stot = Int(Vv(TxtFacBase) * Val(CmbIva.text) + 0.5) / 100
    'stot = Int(Vv(TxtFacBase) * Val(CmbIva.text)) / 100
    stot = (Vv(TxtFacBase) * Vv(CmbIva.text)) / 100
    stot = Round(stot, 2)
    If Abs(stot - Vv(TxtFacIva)) >= 1 Then
    If (TxtFacIva = "0,00" Or TxtFacIva = "0.00") And CmbIva <> "0" And Not advertido Then
        If MsgBox("Por favor, introduzca el valor correspondiente el iva", vbOKCancel) = vbOK Then
            advertido = True
            TxtFacIva.SetFocus
        End If
        Exit Function
    End If
        
        If MsgBox("Está mal el iva, debería ser " & format(stot, "#0.00") & vbCr & "Si acepta se corregirá el valor", 1) = vbOK Then '
            SeleccionarTxt TxtFacIva
            TxtFacIva.SetFocus
'            TxtFacIva = stot
'            TxtForm TxtFacIva
            Exit Function
        End If
    End If
    ValidarTxtFaciva = True
End Function
Private Sub TxtFacAutorizacion_GotFocus()
'    SeleccionarTxt TxtFacAutorizacion
End Sub

Private Sub TxtFacAutorizacion_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        SendKeys Chr(9)
    End If
End Sub
Private Sub TxtFacNumero_GotFocus()
'    SeleccionarTxt TxtFacNumero
End Sub

Private Sub TxtFacNumero_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        SendKeys Chr(9)
    End If
End Sub


Private Sub TxtFecFac_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        SendKeys Chr(9)
    End If
End Sub

Private Sub TxtFecFac_LostFocus()
    If TxtFecFac > Date Then
        MsgBox "La Fecha no puede ser posterior al dia de hoy.Por favor revise sus datos"
        TxtFecFac.SetFocus
        Exit Sub
    End If
End Sub
Private Sub TxtManFecRecep_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        SendKeys Chr(9)
    End If
End Sub

Private Sub TxtManFecRecep_LostFocus()
    If TxtManFecRecep > Date Then
        MsgBox "La Fecha de Recepción no puede ser posterior al dia de hoy.Por favor revise sus datos"
        TxtManFecRecep.SetFocus
        Exit Sub
'    ElseIf TxtManFecRecep.text = "__/__/__" Then
'        MsgBox ("El campo Fecha de Recepción es un campo obligatorio, por favor rellenelo")
'        TxtManFecRecep.SetFocus
    End If
End Sub

Private Sub TxtMatricula_Change()
    Dim I As Double
    TxtMatricula.text = UCase(TxtMatricula.text)
    I = Len(TxtMatricula.text)
    TxtMatricula.SelStart = I
End Sub

Private Sub TxtMatricula_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        SendKeys Chr(9)
    End If
End Sub

Private Sub TxtMatricula_LostFocus()
    If Len(TxtMatricula) > 8 Then
        MsgBox ("El formato de la matricula parece erroreo ya que tiene mas de 8 caracteres")
    End If
End Sub

Private Sub TxtMatriculaSiniestro_Change()
    Dim I As Double
    TxtMatriculaSiniestro.text = UCase(TxtMatriculaSiniestro.text)
    I = Len(TxtMatriculaSiniestro.text)
    TxtMatriculaSiniestro.SelStart = I

End Sub

Private Sub TxtMatriculaSiniestro_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys Chr(9)
End Sub

Private Sub TxtMatriculaSiniestro_LostFocus()
    If Len(TxtMatriculaSiniestro) > 8 Then
        MsgBox ("El formato de la matricula parece erroreo ya que tiene mas de 8 caracteres")
    End If
End Sub

Private Sub TxtSinAut_Change()
    Dim I As Double
    TxtSinAut.text = UCase(TxtSinAut.text)
    I = Len(TxtSinAut.text)
    TxtSinAut.SelStart = I

End Sub

Private Sub TxtSinAut_GotFocus()
    TxtSinAut.SelStart = 0
    TxtSinAut.SelLength = 300
End Sub

Private Sub TxtSinAut_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        SendKeys Chr(9)
    End If
End Sub

Private Sub TxtSinAut_LostFocus()
    Dim Rs As New ADODB.Recordset
    If TxtSinFec > Date Then
        Exit Sub
    End If
    If TxtSinAut = "" Then
        Exit Sub
    End If
'    If Len(TxtSinAut.Text) > 8 Then
'        MsgBox "El Número de Autorizacion no puede llevar más de 8 dígitos. Por favor verifique sus datos"
'        TxtSinAut.SetFocus
'        Exit Sub
'    End If
    If Len(TxtSinAut.text) <> 8 Then
        MsgBox "La autorizacion no tiene 8 digitos"
        Exit Sub
    End If
    If TxtSinAut.text <> format(Trim(Str(Val(TxtSinAut.text))), "00000000") Then
        MsgBox "La autorizacion no tiene puede llevar letras"
    End If
    If TxtSinAut <> TxtDetSinAut Then
        TxtDetSinAut = TxtSinAut
    End If
    Rs.Open "select count(*) from facturas_siniestro where NUM_AUTORIZACION='" & TxtSinAut & "' and clave='" & Clavex & "'", Cn, 3, 1
    If Rs(0) > 0 Then
        MsgBox ("El número de autorizacion " & TxtSinAut & " ya existe para la clave en la que esta trabajando")
    End If
    Rs.Close
    End Sub

Private Sub TxtSinBase_GotFocus()
    SeleccionarTxt TxtSinBase
End Sub

Private Sub TxtSinBase_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        SendKeys Chr(9)
    End If
End Sub

Private Sub TxtSinBase_LostFocus()
    TxtSinBase = ResuelvoTxt(TxtSinBase.text)
    TxtForm TxtSinBase
End Sub

Private Sub TxtSinDes_Change()
    Dim I As Double
    TxtSinDes.text = UCase(TxtSinDes.text)
    I = Len(TxtSinDes.text)
    TxtSinDes.SelStart = I
End Sub

Private Sub TxtSinDes_GotFocus()
    SeleccionarTxt TxtSinDes
End Sub

Private Sub TxtSinDes_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        SendKeys Chr(9)
    End If
End Sub

Private Sub TxtSinDto_GotFocus()
    SeleccionarTxt TxtSinDto
End Sub

Private Sub TxtSinDto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        SendKeys Chr(9)
    End If
End Sub

Private Sub TxtSinDto_LostFocus()
    TxtForm TxtSinDto
End Sub

Private Sub TxtSinFec_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys Chr(9)
End Sub


Private Sub TxtSinFec_LostFocus()
    If TxtSinFec > Date Then
        MsgBox "La Fecha no puede ser posterior al dia de hoy.Por favor revise sus datos"
        TxtSinFec.SetFocus
    End If
End Sub

Private Sub TxtSinFecRecep_LostFocus()
    If TxtSinFecRecep > Date Then
        MsgBox "La Fecha de Recepción no puede ser posterior al dia de hoy.Por favor revise sus datos"
        TxtSinFecRecep.SetFocus
        Exit Sub
'    ElseIf TxtSinFecRecep.text = "__/__/__" Then
'        MsgBox ("El campo Fecha de Recepción es un campo obligatorio, por favor rellenelo")
'        TxtSinFecRecep.SetFocus
    End If

End Sub

Private Sub TxtSinIva_GotFocus()
    SeleccionarTxt TxtSinIva
    advertido = False
End Sub

Private Sub TxtSinIva_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        advertido = False
        SendKeys Chr(9)
    End If
End Sub

Private Sub TxtSinIva_LostFocus()
    TxtForm TxtSinIva
Dim stot As Double
    'stot = Int(Vv(TxtSinBase) * Val(CmbSinIva) * (1 - Vv(TxtSinDto) / 100) + 0.5) / 100
    stot = (Vv(TxtSinBase) * Vv(CmbSinIva) * (1 - Vv(TxtSinDto) / 100)) / 100
    stot = Round(stot, 2)
    If Abs(stot - Vv(TxtSinIva)) >= 1 Then
        If (TxtSinIva = "0,00" Or TxtSinIva = "0.00") And CmbSinIva <> "0" And Not advertido Then
           If MsgBox("Por favor, introduzca el valor correspondiente el iva", vbOKCancel) = vbOK Then
                SeleccionarTxt TxtSinIva
                advertido = True
                TxtSinIva.SetFocus
            End If
            Exit Sub
        End If
        If MsgBox("Está mal el iva, debería ser " & format(stot, "#0.00") & vbCr & "Si acepta se podrá corregir el valor", 1) = vbOK And Not advertido Then   '
            SeleccionarTxt TxtSinIva
            TxtSinIva.SetFocus
'            TxtSinIva = stot
'            TxtForm TxtSinIva
        End If
    End If
End Sub

Private Sub TxtSinNum_Change()
    Dim I As Double
    TxtSinNum.text = UCase(TxtSinNum.text)
    I = Len(TxtSinNum.text)
    TxtSinNum.SelStart = I

End Sub

Private Sub TxtSinNum_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        SendKeys Chr(9)
    End If
End Sub

Private Sub TxtSinTot_GotFocus()
    SeleccionarTxt TxtSinTot
End Sub

Private Sub TxtSinTot_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        SendKeys Chr(9)
    End If
End Sub

Private Sub TxtSinTot_LostFocus()
    TxtForm TxtSinTot
Dim stot As Double
Dim desc As Double
Dim Iva As Double
desc = (Vv(TxtSinBase) * Vv(TxtSinDto)) / 100
desc = Round(desc, 2)
Iva = Vv(TxtSinBase) - desc
Iva = (Iva * Vv(CmbSinIva.text)) / 100
stot = Vv(TxtSinBase) - desc
stot = stot + Iva
    'stot = (Vv(TxtSinBase) * (100 + Val(CmbSinIva.text)) * (1 - Vv(TxtSinDto) / 100)) / 100
    'stot = Int(Vv(TxtSinBase) * (100 + Val(CmbSinIva.text)) * (1 - Vv(TxtSinDto) / 100) + 0.5) / 100
    stot = Round(stot, 2)
    If Abs(stot - Vv(TxtSinTot)) >= 1 Then
        If MsgBox("Está mal el total, debería ser " & format(stot, "#0.00") & vbCr & "Si acepta se podrá corregir el valor", 1) = vbOK Then '
            TxtSinTot.SetFocus
'            TxtSinTot = stot
'            TxtForm TxtSinTot
        End If
    End If
End Sub
'**************************************
Private Sub TxtSinFecRecep_GotFocus()
    SeleccionarTxt TxtSinTot
End Sub

Private Sub TxtSinFecRecep_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        SendKeys Chr(9)
    End If
End Sub

'Navegación por las hojas del documento

Private Sub CmdMenos_Click()
Dim Tabla As String
Dim Cuenta As Integer
Dim Rs As New ADODB.Recordset
Dim Rs2 As New ADODB.Recordset
Dim Ima As String
Dim Pagina As Double
Dim TipoFactura As String

If lblpag1 = "0" Then Exit Sub
If lblpag1.Caption = "" Then
   Exit Sub
End If
If lblpag1.Caption = "1" Then
   Exit Sub
End If

Pagina = CInt(lblpag1) - 1
lblpag1 = lblpag1 - 1

If TabFacturas.Tab = 0 Then
    OptTipo(0).value = True
ElseIf TabFacturas.Tab = 1 Then
    OptTipo(1).value = True
End If

If OptTipo(0).value = True Then
    TipoFactura = "M"
ElseIf OptTipo(1).value = True Then
    TipoFactura = "S"
End If

Rs.Open "select * from tif where idfactura=" & AdoConsultas.Recordset.Fields("IDFACTURA") & " and tipofactura='" & TipoFactura & "' and npag=" & Pagina, Cn, 3, 1
If Rs!IDOC = "S" Or IsNull(Rs!IDOC) Then
    If OptTipo(0).value = True Then
       Rs2.Open "select * from e_obje00  where idficha=" & AdoConsultas.Recordset.Fields("IDFACTURA") & " and idtbl<>2 and idtbl<>3", Cn, 3, 1
          If Rs2!idvol = 1 Then
             Tabla = "VOL_MANTENIMIENTOS"
          ElseIf Rs2!idvol = 4 Then
              Tabla = "VOL_RECHA_MANT"
          End If
       Rs2.Close
    ElseIf OptTipo(1).value = True Then
       Rs2.Open "select * from e_obje00  where idficha=" & AdoConsultas.Recordset.Fields("IDFACTURA") & " and idtbl<>1 and idtbl<>4", Cn, 3, 1
          If Rs2!idvol = 1 Then
             Tabla = "VOL_SINIESTROS"
          ElseIf Rs2!idvol = 2 Then
             Tabla = "VOL_SINIESTROS"
          ElseIf Rs2!idvol = 3 Then
              Tabla = "VOL_RECHA_SIN"
          End If
       Rs2.Close
    End If
    Ima = IDOC.ImagenObjeto(Tabla, AdoConsultas.Recordset.Fields("IDFACTURA"), Pagina)
    LblRuta.Caption = Ima
    AxView.Visualizar "Visualizador", Ima
Else
    Ima = Rs!RutaOrigen & Rs!NOMBREFICHERO
    AxView.Visualizar "Visualizador", Ima
End If
Rs.Close

End Sub

Private Sub CmdMasv_Click()
Dim Tabla As String
Dim Rs As New ADODB.Recordset
Dim Rs2 As New ADODB.Recordset
Dim Cuenta As Integer
Dim TipoFactura As String
Dim Estado As String
Dim Ima As String
Dim Pagina As Integer

If lblpag1 = "0" Then Exit Sub
If lblpag1.Caption = "" Then
   Exit Sub
End If
If lblpag1.Caption = lblpag3.Caption Then
   Exit Sub
End If

Pagina = CInt(lblpag1) + 1
lblpag1 = lblpag1 + 1

If TabFacturas.Tab = 0 Then
    OptTipo(0).value = True
ElseIf TabFacturas.Tab = 1 Then
    OptTipo(1).value = True
    
End If


If OptTipo(0).value = True Then
    TipoFactura = "M"
ElseIf OptTipo(1).value = True Then
    TipoFactura = "S"
Else
    TipoFactura = TipoFactura
End If

Rs.Open "select * from tif where idfactura=" & AdoConsultas.Recordset.Fields("IDFACTURA") & " and tipofactura='" & TipoFactura & "' and npag=" & Pagina, Cn, 3, 1
If Rs!IDOC = "S" Or IsNull(Rs!IDOC) Then
    If OptTipo(0).value = True Then
       Rs2.Open "select * from e_obje00  where idficha=" & AdoConsultas.Recordset.Fields("IDFACTURA") & " and idtbl<>2 and idtbl<>3", Cn, 3, 1
          If Rs2!idvol = 1 Then
             Tabla = "VOL_MANTENIMIENTOS"
          ElseIf Rs2!idvol = 4 Then
              Tabla = "VOL_RECHA_MANT"
          End If
       Rs2.Close
    ElseIf OptTipo(1).value = True Then
       Rs2.Open "select * from e_obje00  where idficha=" & AdoConsultas.Recordset.Fields("IDFACTURA") & " and idtbl<>1 and idtbl<>4", Cn, 3, 1
          If Rs2!idvol = 1 Then
             Tabla = "VOL_SINIESTROS"
          ElseIf Rs2!idvol = 2 Then
             Tabla = "VOL_SINIESTROS"
          ElseIf Rs2!idvol = 3 Then
              Tabla = "VOL_RECHA_SIN"
          End If
       Rs2.Close
    End If
    Ima = IDOC.ImagenObjeto(Tabla, AdoConsultas.Recordset.Fields("IDFACTURA"), Pagina)
    LblRuta.Caption = Ima
    AxView.Visualizar "Visualizador", Ima
Else
    Ima = Rs!RutaOrigen & Rs!NOMBREFICHERO
    AxView.Visualizar "Visualizador", Ima
End If
Rs.Close

End Sub

 


