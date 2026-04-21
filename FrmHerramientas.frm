VERSION 5.00
Object = "{A49CE0E0-C0F9-11D2-B0EA-00A024695830}#1.0#0"; "tidate8.ocx"
Object = "{562E3E04-2C31-4ECE-83F4-4017EEE51D40}#8.0#0"; "todg8.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form FrmHerramientas 
   Caption         =   "Herramientas"
   ClientHeight    =   10290
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   15555
   LinkTopic       =   "Form1"
   ScaleHeight     =   10290
   ScaleWidth      =   15555
   StartUpPosition =   3  'Windows Default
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
      Height          =   2865
      Left            =   30
      TabIndex        =   1
      Top             =   0
      Width           =   15420
      Begin VB.CommandButton CmdImportarExcel 
         Height          =   630
         Left            =   8865
         Picture         =   "FrmHerramientas.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   33
         ToolTipText     =   "Importar Excel con las Condiciones Económicas"
         Top             =   2070
         Visible         =   0   'False
         Width           =   705
      End
      Begin VB.CommandButton CmdInforme 
         Caption         =   "Informe Semanal"
         Height          =   825
         Left            =   13920
         Picture         =   "FrmHerramientas.frx":5C62
         Style           =   1  'Graphical
         TabIndex        =   30
         ToolTipText     =   "Generar Informe Semanal ALD"
         Top             =   1920
         Width           =   1455
      End
      Begin VB.CommandButton CmdImagenesReemplazadas 
         Height          =   630
         Left            =   9585
         Picture         =   "FrmHerramientas.frx":5F6C
         Style           =   1  'Graphical
         TabIndex        =   29
         ToolTipText     =   "BuscarImagenes que han reemplazado a otra imagen"
         Top             =   1350
         Width           =   705
      End
      Begin VB.CommandButton CmdBuscarDuplicados 
         Height          =   630
         Left            =   8865
         Picture         =   "FrmHerramientas.frx":BBBB
         Style           =   1  'Graphical
         TabIndex        =   28
         ToolTipText     =   "Buscar Imagenes asociadas dos veces"
         Top             =   1350
         Width           =   705
      End
      Begin VB.CommandButton Command2 
         Height          =   630
         Left            =   9585
         Picture         =   "FrmHerramientas.frx":117F4
         Style           =   1  'Graphical
         TabIndex        =   27
         ToolTipText     =   "Buscar Facturas sin Imagen Asociada"
         Top             =   675
         Width           =   705
      End
      Begin VB.Frame Frame1 
         Caption         =   "Cambiar Clave"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1680
         Left            =   10935
         TabIndex        =   19
         Top             =   0
         Width           =   4425
         Begin VB.CommandButton Command1 
            Caption         =   "Cambiar"
            Height          =   675
            Left            =   3420
            Picture         =   "FrmHerramientas.frx":11AFE
            Style           =   1  'Graphical
            TabIndex        =   23
            ToolTipText     =   "Realizar búsqueda según parámetros"
            Top             =   900
            Width           =   705
         End
         Begin VB.TextBox Text1 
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
            Left            =   1350
            TabIndex        =   21
            Text            =   "02262400"
            Top             =   1080
            Width           =   1845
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
            Index           =   4
            Left            =   180
            TabIndex        =   22
            Top             =   1125
            Width           =   1125
         End
         Begin VB.Label Label1 
            Caption         =   "Esta opción permite reemplazar la clave de las facturas marcadas por la siguiente:"
            Height          =   780
            Left            =   135
            TabIndex        =   20
            Top             =   405
            Width           =   4020
         End
      End
      Begin VB.ComboBox CmbUsuarios 
         BackColor       =   &H00C0FFFF&
         Height          =   315
         Left            =   5445
         TabIndex        =   18
         Text            =   "CmbUsuarios"
         Top             =   270
         Width           =   5235
      End
      Begin VB.CommandButton CmdBuscar 
         Caption         =   "Buscar"
         Height          =   630
         Left            =   8865
         Picture         =   "FrmHerramientas.frx":18350
         Style           =   1  'Graphical
         TabIndex        =   9
         ToolTipText     =   "Realizar búsqueda según parámetros"
         Top             =   675
         Width           =   705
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
         TabIndex        =   8
         Top             =   240
         Width           =   1845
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
         TabIndex        =   7
         Top             =   810
         Width           =   1845
      End
      Begin VB.OptionButton OptTipo 
         Caption         =   "Mantenimientos"
         Height          =   195
         Index           =   0
         Left            =   720
         TabIndex        =   6
         Top             =   2490
         Width           =   1485
      End
      Begin VB.OptionButton OptTipo 
         Caption         =   "Siniestros"
         Height          =   195
         Index           =   1
         Left            =   2250
         TabIndex        =   5
         Top             =   2490
         Value           =   -1  'True
         Width           =   1095
      End
      Begin VB.CommandButton CmdMaeEmpresas3 
         Height          =   315
         Left            =   3285
         Picture         =   "FrmHerramientas.frx":188DA
         Style           =   1  'Graphical
         TabIndex        =   4
         ToolTipText     =   "Seleccionar Empresa y Nif/Cif"
         Top             =   240
         Width           =   315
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
         TabIndex        =   3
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
         TabIndex        =   2
         Top             =   1845
         Width           =   1845
      End
      Begin TDBDate6Ctl.TDBDate TxtConFecDes 
         Height          =   315
         Left            =   5130
         TabIndex        =   10
         Top             =   1710
         Width           =   1830
         _Version        =   65536
         _ExtentX        =   3228
         _ExtentY        =   556
         Calendar        =   "FrmHerramientas.frx":18A24
         Caption         =   "FrmHerramientas.frx":18B27
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         DropDown        =   "FrmHerramientas.frx":18B8C
         Keys            =   "FrmHerramientas.frx":18BAA
         Spin            =   "FrmHerramientas.frx":18C08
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
      Begin MSAdodcLib.Adodc AdoConsultas 
         Height          =   330
         Left            =   180
         Top             =   540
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
      Begin TDBDate6Ctl.TDBDate TxtConFecHas 
         Height          =   315
         Left            =   5130
         TabIndex        =   24
         Top             =   2070
         Width           =   1830
         _Version        =   65536
         _ExtentX        =   3228
         _ExtentY        =   556
         Calendar        =   "FrmHerramientas.frx":18C30
         Caption         =   "FrmHerramientas.frx":18D33
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         DropDown        =   "FrmHerramientas.frx":18D98
         Keys            =   "FrmHerramientas.frx":18DB6
         Spin            =   "FrmHerramientas.frx":18E14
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
      Begin MSComDlg.CommonDialog cd 
         Left            =   9855
         Top             =   2205
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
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
         Height          =   330
         Left            =   5940
         TabIndex        =   26
         Top             =   2475
         Width           =   1005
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
         Left            =   3600
         TabIndex        =   25
         Top             =   2475
         Width           =   2265
      End
      Begin VB.Label Label14 
         Alignment       =   1  'Right Justify
         Caption         =   "Usuario"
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
         Left            =   4185
         TabIndex        =   17
         Top             =   330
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
         TabIndex        =   16
         Top             =   330
         Width           =   435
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
         TabIndex        =   15
         Top             =   900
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
         Left            =   3960
         TabIndex        =   14
         Top             =   1770
         Width           =   1125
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
         Left            =   3960
         TabIndex        =   13
         Top             =   2130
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
         TabIndex        =   12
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
         TabIndex        =   11
         Top             =   1890
         Width           =   1125
      End
   End
   Begin TrueOleDBGrid80.TDBGrid GrdConsultas 
      Bindings        =   "FrmHerramientas.frx":18E3C
      Height          =   6555
      Left            =   0
      TabIndex        =   0
      Top             =   3705
      Width           =   15495
      _ExtentX        =   27331
      _ExtentY        =   11562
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
      Columns(6).Caption=   "Usuario"
      Columns(6).DataField=   "usu"
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   4
      Columns(7)._MaxComboItems=   5
      Columns(7).Caption=   "Elige"
      Columns(7).DataField=   "Elige"
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   8
      Splits(0)._UserFlags=   0
      Splits(0).RecordSelectorWidth=   503
      Splits(0)._SavedRecordSelectors=   -1  'True
      Splits(0)._GSX_SAVERECORDSELECTORS=   0
      Splits(0).DividerColor=   13160660
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=8"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
      Splits(0)._ColumnProps(4)=   "Column(0)._ColStyle=8196"
      Splits(0)._ColumnProps(5)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(6)=   "Column(1).Width=2725"
      Splits(0)._ColumnProps(7)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(8)=   "Column(1)._WidthInPix=2646"
      Splits(0)._ColumnProps(9)=   "Column(1)._ColStyle=8196"
      Splits(0)._ColumnProps(10)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(11)=   "Column(2).Width=2725"
      Splits(0)._ColumnProps(12)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(13)=   "Column(2)._WidthInPix=2646"
      Splits(0)._ColumnProps(14)=   "Column(2)._ColStyle=8196"
      Splits(0)._ColumnProps(15)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(16)=   "Column(3).Width=2725"
      Splits(0)._ColumnProps(17)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(18)=   "Column(3)._WidthInPix=2646"
      Splits(0)._ColumnProps(19)=   "Column(3)._ColStyle=8196"
      Splits(0)._ColumnProps(20)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(21)=   "Column(4).Width=2725"
      Splits(0)._ColumnProps(22)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(23)=   "Column(4)._WidthInPix=2646"
      Splits(0)._ColumnProps(24)=   "Column(4)._ColStyle=8196"
      Splits(0)._ColumnProps(25)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(26)=   "Column(5).Width=2725"
      Splits(0)._ColumnProps(27)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(28)=   "Column(5)._WidthInPix=2646"
      Splits(0)._ColumnProps(29)=   "Column(5)._ColStyle=8196"
      Splits(0)._ColumnProps(30)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(31)=   "Column(6).Width=8546"
      Splits(0)._ColumnProps(32)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(33)=   "Column(6)._WidthInPix=8467"
      Splits(0)._ColumnProps(34)=   "Column(6)._ColStyle=8196"
      Splits(0)._ColumnProps(35)=   "Column(6).Order=7"
      Splits(0)._ColumnProps(36)=   "Column(7).Width=1244"
      Splits(0)._ColumnProps(37)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(38)=   "Column(7)._WidthInPix=1164"
      Splits(0)._ColumnProps(39)=   "Column(7)._ColStyle=1"
      Splits(0)._ColumnProps(40)=   "Column(7).Order=8"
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
      _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=44,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(5)   =   ":id=0,.fontname=Tahoma"
      _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bgcolor=&H80000018&"
      _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
      _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=41"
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
      _StyleDefs(30)  =   "Splits(0).Columns(0).Style:id=28,.parent=13,.locked=-1"
      _StyleDefs(31)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=14"
      _StyleDefs(32)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=15"
      _StyleDefs(33)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=17"
      _StyleDefs(34)  =   "Splits(0).Columns(1).Style:id=32,.parent=13,.locked=-1"
      _StyleDefs(35)  =   "Splits(0).Columns(1).HeadingStyle:id=29,.parent=14"
      _StyleDefs(36)  =   "Splits(0).Columns(1).FooterStyle:id=30,.parent=15"
      _StyleDefs(37)  =   "Splits(0).Columns(1).EditorStyle:id=31,.parent=17"
      _StyleDefs(38)  =   "Splits(0).Columns(2).Style:id=46,.parent=13,.locked=-1"
      _StyleDefs(39)  =   "Splits(0).Columns(2).HeadingStyle:id=43,.parent=14"
      _StyleDefs(40)  =   "Splits(0).Columns(2).FooterStyle:id=44,.parent=15"
      _StyleDefs(41)  =   "Splits(0).Columns(2).EditorStyle:id=45,.parent=17"
      _StyleDefs(42)  =   "Splits(0).Columns(3).Style:id=59,.parent=13,.locked=-1"
      _StyleDefs(43)  =   "Splits(0).Columns(3).HeadingStyle:id=56,.parent=14"
      _StyleDefs(44)  =   "Splits(0).Columns(3).FooterStyle:id=57,.parent=15"
      _StyleDefs(45)  =   "Splits(0).Columns(3).EditorStyle:id=58,.parent=17"
      _StyleDefs(46)  =   "Splits(0).Columns(4).Style:id=50,.parent=13,.locked=-1"
      _StyleDefs(47)  =   "Splits(0).Columns(4).HeadingStyle:id=47,.parent=14"
      _StyleDefs(48)  =   "Splits(0).Columns(4).FooterStyle:id=48,.parent=15"
      _StyleDefs(49)  =   "Splits(0).Columns(4).EditorStyle:id=49,.parent=17"
      _StyleDefs(50)  =   "Splits(0).Columns(5).Style:id=55,.parent=13,.locked=-1"
      _StyleDefs(51)  =   "Splits(0).Columns(5).HeadingStyle:id=52,.parent=14"
      _StyleDefs(52)  =   "Splits(0).Columns(5).FooterStyle:id=53,.parent=15"
      _StyleDefs(53)  =   "Splits(0).Columns(5).EditorStyle:id=54,.parent=17"
      _StyleDefs(54)  =   "Splits(0).Columns(6).Style:id=63,.parent=13,.locked=-1"
      _StyleDefs(55)  =   "Splits(0).Columns(6).HeadingStyle:id=60,.parent=14"
      _StyleDefs(56)  =   "Splits(0).Columns(6).FooterStyle:id=61,.parent=15"
      _StyleDefs(57)  =   "Splits(0).Columns(6).EditorStyle:id=62,.parent=17"
      _StyleDefs(58)  =   "Splits(0).Columns(7).Style:id=67,.parent=13,.alignment=2"
      _StyleDefs(59)  =   "Splits(0).Columns(7).HeadingStyle:id=64,.parent=14"
      _StyleDefs(60)  =   "Splits(0).Columns(7).FooterStyle:id=65,.parent=15"
      _StyleDefs(61)  =   "Splits(0).Columns(7).EditorStyle:id=66,.parent=17"
      _StyleDefs(62)  =   "Named:id=33:Normal"
      _StyleDefs(63)  =   ":id=33,.parent=0"
      _StyleDefs(64)  =   "Named:id=34:Heading"
      _StyleDefs(65)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(66)  =   ":id=34,.wraptext=-1"
      _StyleDefs(67)  =   "Named:id=35:Footing"
      _StyleDefs(68)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(69)  =   "Named:id=36:Selected"
      _StyleDefs(70)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(71)  =   "Named:id=37:Caption"
      _StyleDefs(72)  =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(73)  =   "Named:id=38:HighlightRow"
      _StyleDefs(74)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(75)  =   "Named:id=39:EvenRow"
      _StyleDefs(76)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(77)  =   "Named:id=40:OddRow"
      _StyleDefs(78)  =   ":id=40,.parent=33"
      _StyleDefs(79)  =   "Named:id=41:RecordSelector"
      _StyleDefs(80)  =   ":id=41,.parent=34"
      _StyleDefs(81)  =   "Named:id=42:FilterBar"
      _StyleDefs(82)  =   ":id=42,.parent=33"
      _StyleDefs(83)  =   "Named:id=51:Rojo"
      _StyleDefs(84)  =   ":id=51,.parent=39,.bgcolor=&HB3A6F0&"
   End
   Begin MSComctlLib.ProgressBar Barra 
      Height          =   375
      Left            =   45
      TabIndex        =   31
      Top             =   3240
      Visible         =   0   'False
      Width           =   15405
      _ExtentX        =   27173
      _ExtentY        =   661
      _Version        =   393216
      Appearance      =   1
   End
   Begin VB.Label Label2 
      Caption         =   "Label2"
      Height          =   285
      Left            =   45
      TabIndex        =   32
      Top             =   2925
      Visible         =   0   'False
      Width           =   8430
   End
End
Attribute VB_Name = "FrmHerramientas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

 Dim sqlmax As String
Private Sub CmdBuscar_Click()
 Dim Sql                As String
    MousePointer = vbHourglass
    On Error Resume Next
    Cn.Execute "drop table Aux_" & IdUsuActivo
    If OptTipo(0) Then
        Sql = "SELECT f.*,u.nombre+' '+u.apellidos as usu, 0 as elige into Aux_" & IdUsuActivo & " FROM FACTURAS_MANTENIMIENTO as f LEFT JOIN usuarios u ON f.idusuario=u.idusuario WHERE NIF LIKE '%" & TxtConNif & "%' and " & _
              "NUM_FACTURA LIKE '%" & TxtConNum & "%' AND NUM_AUTORIZACION LIKE '%" & TxtConAuto & "%' AND f.CLAVE LIKE '%" & TxtConClave & "%' "
    Else
        Sql = "SELECT f.*,u.nombre+' '+u.apellidos as usu,0 as elige  into Aux_" & IdUsuActivo & " FROM FACTURAS_SINIESTRO f LEFT JOIN usuarios u ON f.idusuario=u.idusuario WHERE NIF LIKE '%" & TxtConNif & "%' AND " & _
              "NUM_FACTURA LIKE '%" & TxtConNum & "%'  AND NUM_AUTORIZACION LIKE '%" & TxtConAuto & "%' AND f.CLAVE LIKE '%" & TxtConClave & "%' "
    End If
    If CmbUsuarios.ListIndex > -1 Then
        Sql = Sql & " and f.idusuario=" & CmbUsuarios.ItemData(CmbUsuarios.ListIndex)
    End If
    
    If TxtConFecDes = "" = False Then Sql = Sql & "AND FECHA>='" & TxtConFecDes & "' "
    If TxtConFecHas = "" = False Then Sql = Sql & "AND FECHA<='" & TxtConFecHas & "' "
    Cn.Execute Sql
    sqlmax = Sql
    AdoConsultas.ConnectionString = CadenaConexion
    AdoConsultas.RecordSource = "select * from Aux_" & IdUsuActivo
    AdoConsultas.Refresh
    LblTotalRegistrosConsulta.Caption = GrdConsultas.ApproxCount
    MousePointer = vbDefault
End Sub

Private Sub CmdBuscarDuplicados_Click()
Dim Sql As String
Dim Rs As New ADODB.Recordset

MousePointer = vbHourglass
On Error Resume Next
Cn.Execute "DROP TABLE AUXEOBJ00_" & IdUsuActivo
Cn.Execute "DROP TABLE FICHEROSINEXISTENTES_" & IdUsuActivo
On Error GoTo 0
Cn.Execute "SELECT * Into AUXEOBJ00_" & IdUsuActivo & " From E_OBJE00 Where (IdObj > 310306) And (IDFICHA > -1)"
Sql = "SELECT DISTINCT AUXEOBJ00_" & IdUsuActivo & ".idobj, AUXEOBJ00_" & IdUsuActivo & ".idficha" & _
        " INTO FICHEROSINEXISTENTES_" & IdUsuActivo & _
        " From AUXEOBJ00_" & IdUsuActivo & _
        " LEFT JOIN TIF ON ISNULL(TIF.idobj,'')= ISNULL(AUXEOBJ00_" & IdUsuActivo & ".idobj,'')" & _
        " Where Tif.IdObj Is Null"
Cn.Execute Sql
If OptTipo(0).value = True Then
    Sql = "SELECT     * FROM         FICHEROSINEXISTENTES_" & IdUsuActivo & " INNER JOIN" & _
              " FACTURAS_MANTENIMIENTO ON FICHEROSINEXISTENTES_" & IdUsuActivo & ".idficha = FACTURAS_MANTENIMIENTO.IDFACTURA"
Else
    Sql = "SELECT     * FROM         FICHEROSINEXISTENTES_" & IdUsuActivo & " INNER JOIN" & _
              " FACTURAS_SINIESTRO ON FICHEROSINEXISTENTES_" & IdUsuActivo & ".idficha = FACTURAS_SINIESTRO.IDFACTURA"
End If
If TxtConClave.text <> "" Then
    Sql = Sql & " WHERE CLAVE='" & TxtConClave.text & "' order by idfactura desc"
End If

AdoConsultas.ConnectionString = CadenaConexion
AdoConsultas.RecordSource = Sql
AdoConsultas.Refresh
LblTotalRegistrosConsulta.Caption = AdoConsultas.Recordset.RecordCount
MousePointer = Default
End Sub

Private Sub CmdImagenesReemplazadas_Click()
    FrmImagenesSolapadas.Visible = True
End Sub

Private Sub CmdImportarExcel_Click()
    cd.Filter = "Archivos excel *.xls|*.xls"
    cd.ShowOpen
    RutaExcel2 = cd.filename
    Unload Me
    If RutaExcel2 = "" Then
        Exit Sub
    End If
    'LLAMADA A LA FUNCIÓN QUE HA DE VOLCAR LOS DATOS DEL EXCEL

End Sub

Private Sub CmdInforme_Click()
Dim Rs As New ADODB.Recordset
Dim Rs2 As New ADODB.Recordset
Dim Respuesta As Double
Dim Ruta As String
    Rs.Open "select ruta from usuarios_ruta where idusuario=-22", Cn, 3, 1
    If Rs.EOF Then
         cd.DialogTitle = "Seleccione algun fichero de la ruta donde se generará el excel de informe semanal"
         cd.ShowOpen
         If cd.filename <> "" Then
            Ruta = Mid(cd.filename, 1, InStrRev(cd.filename, "\"))
            Cn.Execute "insert into usuarios_ruta (idusuario,ruta) values(-22,'" & Ruta & "')"
         End If
    Else
        If Dir(Rs!Ruta, vbDirectory) = "" Then
         cd.DialogTitle = "Seleccione algun fichero de la ruta donde se generará el excel de informe semanal"
         cd.ShowOpen
         If cd.filename <> "" Then
            Ruta = Mid(cd.filename, 1, InStrRev(cd.filename, "\"))
            Cn.Execute "update usuarios_ruta set ruta='" & Ruta & "' where idusuario=-22"
         End If
        End If
    End If
    Rs.Close
Respuesta = MsgBox("Va a general el informe semanal. ¿Quiere comenzar?", vbYesNo)
If Respuesta = 7 Then
    Exit Sub
End If
Barra.Visible = True


SqlWhere = ""
Rs.Open " SELECT CLAVE AS CLAVES FROM FACTURAS_MANTENIMIENTO WHERE  (INFSEM = 'N') AND EXPORTADO='S' GROUP BY CLAVE", Cn, 3, 1
    Entregas = Rs.RecordCount
    Claves = Rs.RecordCount
    Mantenimiento = Rs.RecordCount
    Do While Not Rs.EOF
        SqlWhere = SqlWhere & "CLAVE='" & Rs!Claves & "' OR "
        Rs.MoveNext
    Loop
Rs.Close

Rs.Open " SELECT CLAVE AS CLAVES FROM FACTURAS_SINIESTRO WHERE  (INFSEM = 'N') AND EXPORTADO='S' GROUP BY CLAVE", Cn, 3, 1
    Entregas = Entregas + Rs.RecordCount
    Claves = Claves + Rs.RecordCount
    Siniestros = Rs.RecordCount
    Do While Not Rs.EOF
        SqlWhere = SqlWhere & "CLAVE='" & Rs!Claves & "' OR "
        Rs.MoveNext
    Loop
Rs.Close
SqlWhere = Mid(SqlWhere, 1, Len(SqlWhere) - 3)

Dias = 0
TotFac = 0
FacRev = 0
FacRech = 0
FacIndexadas = 0
FacTras = 0
TotFacRECH = 0
'FacInc = TxtFacInc
FacInc = 0

Dim Pp As Integer
Pp = 0

'SACAMOS LOS DATOS DE MANTENIMIENTO
Rs.Open "SELECT CLAVE,fecha_envio FROM FACTURAS_MANTENIMIENTO WHERE  (INFSEM = 'N') AND EXPORTADO='S' group by clave,fecha_envio", Cn, 3, 1

Barra.Max = Rs.RecordCount

Do While Not Rs.EOF
    DoEvents
    Label2.Caption = "Recopilando datos de las facturas de Mantenimiento " & Rs!Clave
    Label2.Visible = True
    Pp = Pp + 1
    Barra.value = Pp
    
    Clave = Rs!Clave
    Rs2.Open "select max(fecha_indexacion) from facturas_mantenimiento where clave='" & Rs!Clave & "'", Cn, 3, 1
        If Not IsNull(Rs!FECHA_ENVIO) Then
            Dias = Dias + (DateDiff("d", Rs!FECHA_ENVIO, Rs2(0))) + 1
        End If
    Rs2.Close
    
    'SACAMOS EL NUMERO DE FACTURAS QUE HAN SIDO PROCESADAS CORRECTAMENTE; FACTURAS INDEXADAS SIN RECHAZO
    Rs2.Open "SELECT COUNT(*) AS TOTFAC FROM FACTURAS_mantenimiento WHERE CLAVE='" & Clave & "' AND RECHAZADA='N'", Cn, 3, 1
        TotFac = TotFac + Rs2!TotFac
    Rs2.Close

    Rs2.Open "SELECT COUNT(*) AS TOTFACRECH FROM FACTURAS_mantenimiento WHERE CLAVE='" & Clave & "' AND RECHAZADA='S'", Cn, 3, 1
        TotFacRECH = TotFacRECH + Rs2!TotFacRECH
    Rs2.Close

    
    'SACAMOS LAS IMAGENES ASOCIADAS A FACTURAS
    Rs2.Open "SELECT COUNT(*) AS FacRev FROM E_OBJE00 INNER JOIN FACTURAS_MANTENIMIENTO ON E_OBJE00.IDFICHA = FACTURAS_MANTENIMIENTO.IDFACTURA" & _
                 " WHERE     (FACTURAS_MANTENIMIENTO.CLAVE = '" & Clave & "') and e_obje00.idtbl=1 and rechazada='N'", Cn, 3, 1
      FacRev = FacRev + Rs2!FacRev
    Rs2.Close
    
    'SACAMOS LAS IMAGENES ASOCIADAS A FACTURAS RECHAZADAS
    Rs2.Open "SELECT COUNT(*) AS FacRech FROM E_OBJE00 INNER JOIN FACTURAS_MANTENIMIENTO ON E_OBJE00.IDFICHA = FACTURAS_MANTENIMIENTO.IDFACTURA" & _
                 " WHERE     (FACTURAS_MANTENIMIENTO.CLAVE = '" & Clave & "') AND RECHAZADA='S' and e_obje00.idtbl=1", Cn, 3, 1
        FacRech = FacRech + Rs2!FacRech
    Rs2.Close
    
    'SACAMOS EL TOTAL DE TIF ESCANEADOS PARA TODAS LAS ENTREGAS
    Rs2.Open "SELECT idobj  FROM E_OBJE00 INNER JOIN FACTURAS_MANTENIMIENTO ON E_OBJE00.IDFICHA = FACTURAS_MANTENIMIENTO.IDFACTURA" & _
               " WHERE     (FACTURAS_MANTENIMIENTO.CLAVE = '" & Clave & "') and e_obje00.idtbl=1", Cn, 3, 1
      IdFicher = Rs2!IdObj
    Rs2.Close
    
    Rs2.Open "select * from tif where idobj=" & IdFicher
      RutaFich = Rs2!RutaOrigen
    Rs2.Close
    p = 0
    RutaFich = Mid(RutaFich, 1, Len(RutaFich) - 1)
    p = InStrRev(RutaFich, "\") + 1
    RutaFich = Mid(RutaFich, 1, p - 1)
    
    Rs2.Open "select count(*) as FacIndexadas from tif where rutaorigen LIKE '" & RutaFich & "%'", Cn, 3, 1
      FacIndexadas = FacIndexadas + Rs2!FacIndexadas
    Rs2.Close

    'SACAMOS LAS IMAGENES NO INDEXADAS
    Rs2.Open "select count(*) as factras from tif where rutaorigen LIKE '%" & RutaFich & "%' and estado='I'", Cn, 3, 1
      FacTras = FacTras + (Rs2!FacTras)
      'FacTras = FacTras - FacInc
    Rs2.Close
    Rs.MoveNext
Loop
Rs.Close
If Dias > 0 And Mantenimiento > 0 Then
    MediaClaveMantenimiento = Dias / Mantenimiento
Else
    MediaClaveMantenimiento = 0
End If
'SACAMOS LOS DATOS DE SINIESTRO
Rs.Open " SELECT CLAVE,fecha_envio FROM FACTURAS_SINIESTRO WHERE  (INFSEM = 'N') and exportado='S' group by clave,fecha_envio", Cn, 3, 1
If Rs.RecordCount > 0 Then
    Barra.Max = Rs.RecordCount
End If
If Rs.EOF = False Then
    Label2.Caption = "Recopilando datos de las facturas de Siniestro " & Rs!Clave
End If
Pp = 0
Do While Not Rs.EOF
    DoEvents
    Pp = Pp + 1
    Barra.value = Pp
    Clave = Rs!Clave
    Label2.Caption = "Recopilando datos de las facturas de Siniestro " & Rs!Clave
    Rs2.Open "select max(fecha_indexacion) from FACTURAS_SINIESTRO where clave='" & Rs!Clave & "'", Cn, 3, 1
        If Not IsNull(Rs!FECHA_ENVIO) Then
            Dias = Dias + (DateDiff("d", Rs!FECHA_ENVIO, Rs2(0)) + 1)
        End If
    Rs2.Close
    
    'SACAMOS EL NUMERO DE FACTURAS QUE HAN SIDO PROCESADAS CORRECTAMENTE; FACTURAS INDEXADAS SIN RECHAZO
    Rs2.Open "SELECT COUNT(*) AS TOTFAC FROM FACTURAS_SINIESTRO WHERE CLAVE='" & Clave & "' AND RECHAZADA='N'", Cn, 3, 1
        TotFac = TotFac + Rs2!TotFac
    Rs2.Close
    
    
    Rs2.Open "SELECT COUNT(*) AS TOTFACRECH FROM FACTURAS_siniestro WHERE CLAVE='" & Clave & "' AND RECHAZADA='S'", Cn, 3, 1
        TotFacRECH = TotFacRECH + Rs2!TotFacRECH
    Rs2.Close

    'SACAMOS LAS IMAGENES ASOCIADAS A FACTURAS
    Rs2.Open "SELECT COUNT(*) AS FacRev FROM E_OBJE00 INNER JOIN FACTURAS_SINIESTRO ON E_OBJE00.IDFICHA = FACTURAS_SINIESTRO.IDFACTURA" & _
                 " WHERE     (FACTURAS_SINIESTRO.CLAVE = '" & Clave & "') and e_obje00.idtbl=2 and rechazada='N'", Cn, 3, 1
      FacRev = FacRev + Rs2!FacRev
    Rs2.Close
    
    'SACAMOS LAS IMAGENES ASOCIADAS A FACTURAS RECHAZADAS
    Rs2.Open "SELECT COUNT(*) AS FacRech FROM E_OBJE00 INNER JOIN FACTURAS_SINIESTRO ON E_OBJE00.IDFICHA = FACTURAS_SINIESTRO.IDFACTURA" & _
                 " WHERE     (FACTURAS_SINIESTRO.CLAVE = '" & Clave & "') AND RECHAZADA='S' and e_obje00.idtbl=2", Cn, 3, 1
        FacRech = FacRech + Rs2!FacRech
    Rs2.Close
    
    'SACAMOS EL TOTAL DE TIF ESCANEADOS PARA TODAS LAS ENTREGAS
    Rs2.Open "SELECT idobj  FROM E_OBJE00 INNER JOIN FACTURAS_SINIESTRO ON E_OBJE00.IDFICHA = FACTURAS_SINIESTRO.IDFACTURA" & _
               " WHERE     (FACTURAS_SINIESTRO.CLAVE = '" & Clave & "') and e_obje00.idtbl=2", Cn, 3, 1
        IdFicher = Rs2!IdObj
    Rs2.Close
    
    Rs2.Open "select * from tif where idobj=" & IdFicher
      RutaFich = Rs2!RutaOrigen
    Rs2.Close
    
    RutaFich = Mid(RutaFich, 1, Len(RutaFich) - 1)
    p = InStrRev(RutaFich, "\") + 1
    RutaFich = Mid(RutaFich, 1, p - 1)
        
    Rs2.Open "select count(*) as FacIndexadas from tif where rutaorigen LIKE'%" & RutaFich & "%'", Cn, 3, 1
      FacIndexadas = FacIndexadas + Rs2!FacIndexadas
    Rs2.Close

    'SACAMOS LAS IMAGENES NO INDEXADAS Y QUE NO SON INCIDENCIA
    Rs2.Open "select count(*) as factras from tif where rutaorigen LIKE'%" & RutaFich & "%' and estado='I'", Cn, 3, 1
      FacTras = FacTras + (Rs2!FacTras)
      'FacTras = FacTras - FacInc
    Rs2.Close
    Rs.MoveNext
Loop
Rs.Close
MediaClave = Dias / Claves
'MediaClave = (MediaClaveMantenimiento + MediaClaveSiniestro) / 2
FacTras = FacTras - FacInc
      
Barra.Visible = False
Label2.Caption = "Generando Excel"
GenerarExcelSemanal
  
  
Rs.Open " SELECT CLAVE FROM FACTURAS_MANTENIMIENTO WHERE  (INFSEM = 'N') AND EXPORTADO='S' group by clave", Cn, 3, 1
Do While Not Rs.EOF
    Cn.Execute "UPDATE FACTURAS_MANTENIMIENTO SET INFSEM='S' WHERE CLAVE='" & Rs!Clave & "'"
    Rs.MoveNext
Loop
Rs.Close

Rs.Open " SELECT CLAVE FROM FACTURAS_SINIESTRO WHERE  (INFSEM = 'N') AND EXPORTADO='S' group by clave", Cn, 3, 1
Do While Not Rs.EOF
    Cn.Execute "UPDATE FACTURAS_SINIESTRO SET INFSEM='S' WHERE CLAVE='" & Rs!Clave & "'"
    Rs.MoveNext
Loop
Rs.Close
Label2.Visible = False
MsgBox ("Informe generado correctamente")



End Sub

Private Sub Command1_Click()
    Dim I As Integer
    AdoConsultas.Recordset.Update
    Cn.Execute "update facturas_" & IIf(OptTipo(0), "MANTENIMIENTO", "SINIESTRO") & " set clave='" & Text1.text & "' where idfactura in(select idfactura from aux_" & IdUsuActivo & " where elige<>0)"
    'For i = 0 To AdoConsultas.Recordset.RecordCount - 1
    'Next
    'On Error Resume Next
    Cn.Execute "drop table Aux_" & IdUsuActivo
    Cn.Execute sqlmax
    AdoConsultas.Refresh

End Sub

Private Sub Command2_Click()
 Dim Sql                As String
    MousePointer = vbHourglass
    On Error Resume Next
    Cn.Execute "drop table Aux_" & IdUsuActivo
    If OptTipo(0) Then
        Sql = "SELECT f.*,u.nombre+' '+u.apellidos as usu, 0 as elige into Aux_" & IdUsuActivo & " FROM FACTURAS_MANTENIMIENTO as f,usuarios as u WHERE NIF LIKE '%" & TxtConNif & "%' and " & _
              "NUM_FACTURA LIKE '%" & TxtConNum & "%' AND NUM_AUTORIZACION LIKE '%" & TxtConAuto & "%' AND f.CLAVE LIKE '%" & TxtConClave & "%'  AND f.idusuario*=u.idusuario "
    Else
        Sql = "SELECT f.*,u.nombre+' '+u.apellidos as usu,0 as elige  into Aux_" & IdUsuActivo & " FROM FACTURAS_SINIESTRO f,usuarios as u  WHERE NIF LIKE '%" & TxtConNif & "%' AND " & _
              "NUM_FACTURA LIKE '%" & TxtConNum & "%'  AND NUM_AUTORIZACION LIKE '%" & TxtConAuto & "%' AND f.CLAVE LIKE '%" & TxtConClave & "%'  AND f.idusuario*=u.idusuario "
    End If
    If CmbUsuarios.ListIndex > -1 Then
        Sql = Sql & " and f.idusuario=" & CmbUsuarios.ItemData(CmbUsuarios.ListIndex)
    End If
    
    If TxtConFecDes = "" = False Then Sql = Sql & "AND FECHA>='" & TxtConFecDes & "' "
    If TxtConFecHas = "" = False Then Sql = Sql & "AND FECHA<='" & TxtConFecHas & "' "
    Cn.Execute Sql
    sqlmax = Sql
    
    Cn.Execute "drop table aux2_" & IdUsuActivo
    Cn.Execute "SELECT     Aux_" & IdUsuActivo & ".IDFACTURA, Aux_" & IdUsuActivo & ".NUM_AUTORIZACION, Aux_" & IdUsuActivo & ".FECHA, Aux_" & IdUsuActivo & ".NUM_FACTURA, Aux_" & IdUsuActivo & ".DESCRIPCION, Aux_" & IdUsuActivo & ".IVA," & _
                      " Aux_" & IdUsuActivo & ".BASE, Aux_" & IdUsuActivo & ".DTO, Aux_" & IdUsuActivo & ".IMPORTE_IVA, Aux_" & IdUsuActivo & ".NIF, Aux_" & IdUsuActivo & ".TOTAL, Aux_" & IdUsuActivo & ".RECHAZADA, Aux_" & IdUsuActivo & ".FECHARECEPCION," & _
                      " Aux_" & IdUsuActivo & ".Clave , Aux_" & IdUsuActivo & ".IdUsuario, Aux_" & IdUsuActivo & ".usu, Aux_" & IdUsuActivo & ".elige" & _
                      "  Into Aux2_" & IdUsuActivo & _
                      "  FROM         Aux_" & IdUsuActivo & " INNER JOIN" & _
                      " E_OBJE00 ON Aux_" & IdUsuActivo & ".IDFACTURA = E_OBJE00.IDFICHA" & _
                      " GROUP BY Aux_" & IdUsuActivo & ".IDFACTURA, Aux_" & IdUsuActivo & ".NUM_AUTORIZACION, Aux_" & IdUsuActivo & ".FECHA, Aux_" & IdUsuActivo & ".NUM_FACTURA, Aux_" & IdUsuActivo & ".DESCRIPCION, Aux_" & IdUsuActivo & ".IVA," & _
                      " Aux_" & IdUsuActivo & ".BASE, Aux_" & IdUsuActivo & ".DTO, Aux_" & IdUsuActivo & ".IMPORTE_IVA, Aux_" & IdUsuActivo & ".NIF, Aux_" & IdUsuActivo & ".TOTAL, Aux_" & IdUsuActivo & ".RECHAZADA, Aux_" & IdUsuActivo & ".FECHARECEPCION," & _
                      " Aux_" & IdUsuActivo & ".Clave , Aux_" & IdUsuActivo & ".IdUsuario, Aux_" & IdUsuActivo & ".usu, Aux_" & IdUsuActivo & ".elige" & _
                      " ORDER BY Aux_" & IdUsuActivo & ".IDFACTURA"
    
    Sql = "SELECT     * From aux_" & IdUsuActivo & " WHERE     (IDFACTURA NOT IN (SELECT     idfactura" & _
             " From aux2_" & IdUsuActivo & " WHERE      aux_" & IdUsuActivo & ".idfactura = aux2_" & IdUsuActivo & ".idfactura)) ORDER BY IDFACTURA"
    AdoConsultas.ConnectionString = CadenaConexion
    'AdoConsultas.RecordSource = "select * from Aux_" & IdUsuActivo
    AdoConsultas.RecordSource = Sql
    AdoConsultas.Refresh
    LblTotalRegistrosConsulta.Caption = GrdConsultas.ApproxCount
    MousePointer = vbDefault
End Sub

Private Sub Form_Load()
'    Cn.Execute "delete from usuarios"
'    Dim cni As New ADODB.Connection
'    cni.ConnectionString = "dsn=isoges2;Pwd=scnsis;User ID=usuarioscn"
'    'cni.ConnectionString = "dsn=ISOGES2;User ID=Initial Catalog=ISOGES2"
'    cni.Open
'    Dim Rs As New ADODB.Recordset
'    Dim Rs2 As New ADODB.Recordset
'    Rs.Open "select * from usuarios ", cni, 3, 1
'    CmbUsuarios.Clear
'    Do Until Rs.EOF
'Dim sql             As String
'        sql = "select distinct idusuario from FACTURAS_SINIESTRO where idusuario=" & Rs!IdUsuario & " union  "
'        sql = sql & "select distinct idusuario from FACTURAS_MANTENIMIENTO where idusuario=" & Rs!IdUsuario
'        Rs2.Open sql, Cn, 3, 1
'        If Not Rs2.EOF Then
'            CmbUsuarios.AddItem Rs!Nombre & " " & Rs!apellidos
'            CmbUsuarios.ItemData(CmbUsuarios.ListCount - 1) = Rs!IdUsuario
'            ' Grabo el nuevo registro en la tabla USUARIOS
'            sql = "INSERT INTO USUARIOS ("
'            sql = sql & "IDUSUARIO,"
'            sql = sql & "NOMBRE,"
'            sql = sql & "APELLIDOS,"
'            sql = sql & "DNI,"
'            sql = sql & "F_NACIMIENTO,"
'            sql = sql & "ESTADO_CIVIL,"
'            sql = sql & "HIJOS,"
'            sql = sql & "DIRECCION,"
'            sql = sql & "CP,"
'            sql = sql & "POBLACION,"
'            sql = sql & "PROVINCIA,"
'            sql = sql & "PAIS,"
'            sql = sql & "TELEFONO,"
'            sql = sql & "TELEFONO2,"
'            sql = sql & "MOVIL,"
'            sql = sql & "OBSERVACIONES,"
'            sql = sql & "PUESTO_TRABAJO,"
'            sql = sql & "TIPOUSUARIO,"
'            sql = sql & "USUARIO,"
'            sql = sql & "CLAVE,"
'            sql = sql & "ACTIVO,"
'            sql = sql & "MAIL,"
'            sql = sql & "SS,"
'            sql = sql & "CC,"
'            sql = sql & "NUMERO)"
'            ' Ahora van los valores
'            sql = sql & "VALUES ("
'            sql = sql & Rs!IdUsuario & ","
'            sql = sql & "'" & Rs!Nombre & "'" & ","
'            sql = sql & "'" & Rs!apellidos & "'" & ","
'            sql = sql & "'" & Rs!DNI & "'" & ","
'            sql = sql & "'" & Rs!F_NACIMIENTO & "'" & ","
'            sql = sql & "'" & Rs!ESTADO_CIVIL & "'" & ","
'            sql = sql & IIf(IsNull(Rs!hijos), 0, Rs!hijos) & ","
'            sql = sql & "'" & Rs!DIRECCION & "'" & ","
'            sql = sql & IIf(IsNull(Rs!CP), 0, Rs!CP) & ","
'            sql = sql & "'" & Rs!POBLACION & "'" & ","
'            sql = sql & "'" & Rs!PROVINCIA & "'" & ","
'            sql = sql & "'" & Rs!PAIS & "'" & ","
'            sql = sql & "'" & Rs!TELEFONO & "'" & ","
'            sql = sql & "'" & Rs!TELEFONO2 & "'" & ","
'            sql = sql & "'" & Rs!MOVIL & "'" & ","
'            sql = sql & "'" & Rs!OBSERVACIONES & "'" & ","
'            sql = sql & "'" & Rs!PUESTO_TRABAJO & "'" & ","
'            sql = sql & "'" & Rs!TIPOUSUARIO & "'" & ","
'            sql = sql & "'" & Rs!Usuario & "'" & ","
'            sql = sql & "'" & Rs!Clave & "'" & ","
'            sql = sql & Rs!ACTIVO & ","
'            sql = sql & "'" & Rs!MAIL & "'" & ","
'            sql = sql & "'" & Rs!SS & "'" & ","
'            sql = sql & "'" & Rs!CC & "'" & ","
'            sql = sql & "'" & Rs!Numero & "'" & ")"
'
'            Cn.Execute sql
'        End If
'        Rs2.Close
'
'        Rs.MoveNext
'    Loop
    GrdConsultas.FetchRowStyle = True
End Sub

Private Sub Form_Unload(Cancel As Integer)
    On Error Resume Next
    Cn.Execute "DROP TABLE FICHEROSINEXISTENTES"
    Cn.Execute "DROP TABLE AUXEOBJE00"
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
    Dim Rs As New ADODB.Recordset
    Dim I As Integer
    AdoConsultas.Recordset.Sort = GrdConsultas.Columns(ColIndex).DataField
    
    If GrdConsultas.Columns(ColIndex).DataField = "Elige" Then
    Rs.Open "select count(*) from aux_" & IdUsuActivo & " where elige=-1", Cn, 3, 1
    If Rs(0) = 0 Then
        Sql = "update    aux_" & IdUsuActivo & " set elige=-1"
    Else
        Sql = "update    aux_" & IdUsuActivo & " set elige=0"
    End If
    Cn.Execute Sql
    AdoConsultas.Refresh
    
    End If
End Sub

