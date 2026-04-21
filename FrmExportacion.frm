VERSION 5.00
Object = "{A49CE0E0-C0F9-11D2-B0EA-00A024695830}#1.0#0"; "tidate8.ocx"
Object = "{562E3E04-2C31-4ECE-83F4-4017EEE51D40}#8.0#0"; "todg8.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{A1FF59A3-0995-11CF-B3E8-00608C82AA8D}#1.6#0"; "PIXEZOCX.OCX"
Object = "{FD1D2C84-4E8F-44D5-B4CB-18C9D294828C}#1.17#0"; "AxIDOC.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form FrmExportacion 
   Caption         =   "Exportación de Facturas"
   ClientHeight    =   10335
   ClientLeft      =   1020
   ClientTop       =   735
   ClientWidth     =   15405
   Icon            =   "FrmExportacion.frx":0000
   LinkTopic       =   "Form2"
   ScaleHeight     =   10335
   ScaleWidth      =   15405
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton CmdRecuentoTif 
      Caption         =   "Recuento de Tif sin indexar en el directorio"
      Height          =   585
      Index           =   2
      Left            =   7200
      Picture         =   "FrmExportacion.frx":058A
      TabIndex        =   50
      ToolTipText     =   "Recuento de Tif sin Indexar"
      Top             =   4365
      Width           =   2970
   End
   Begin VB.Frame Frame5 
      Caption         =   "Nº de Facturas con Incidencia"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   690
      Left            =   12555
      TabIndex        =   49
      Top             =   45
      Width           =   2730
      Begin VB.TextBox TxtFacInc 
         BackColor       =   &H00C0FFFF&
         Height          =   285
         Left            =   105
         TabIndex        =   2
         Top             =   270
         Width           =   2475
      End
   End
   Begin VB.Frame Frame4 
      Caption         =   "Fecha de Envío"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   645
      Left            =   13635
      TabIndex        =   48
      Top             =   765
      Width           =   1650
      Begin TDBDate6Ctl.TDBDate TxtFechaEnvio 
         Height          =   315
         Left            =   135
         TabIndex        =   4
         Top             =   225
         Width           =   1290
         _Version        =   65536
         _ExtentX        =   2275
         _ExtentY        =   556
         Calendar        =   "FrmExportacion.frx":0894
         Caption         =   "FrmExportacion.frx":0997
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         DropDown        =   "FrmExportacion.frx":09FC
         Keys            =   "FrmExportacion.frx":0A1A
         Spin            =   "FrmExportacion.frx":0A78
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
   End
   Begin VB.Frame Frame3 
      Caption         =   "Clave de fichero"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   675
      Left            =   7170
      TabIndex        =   46
      Top             =   1440
      Width           =   8130
      Begin VB.TextBox txtClaveFichero 
         BackColor       =   &H00C0FFFF&
         Height          =   285
         Left            =   360
         MaxLength       =   50
         TabIndex        =   5
         Top             =   270
         Width           =   7515
      End
   End
   Begin VB.Frame FraReExportar 
      Caption         =   "Re Exportación"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5235
      Left            =   210
      TabIndex        =   36
      Top             =   5070
      Width           =   15060
      Begin MSComDlg.CommonDialog Cd 
         Left            =   930
         Top             =   4710
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
      End
      Begin MSAdodcLib.Adodc AdoExpo 
         Height          =   330
         Left            =   9960
         Top             =   3690
         Visible         =   0   'False
         Width           =   1545
         _ExtentX        =   2725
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
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _Version        =   393216
      End
      Begin VB.CommandButton CmdReExportar 
         Caption         =   "ReExportar"
         Height          =   730
         Left            =   12090
         Picture         =   "FrmExportacion.frx":0AA0
         Style           =   1  'Graphical
         TabIndex        =   19
         ToolTipText     =   "Volver a Exportar"
         Top             =   4410
         Width           =   1005
      End
      Begin VB.CommandButton CmdBuscar 
         Caption         =   "Buscar"
         Height          =   585
         Left            =   4410
         Picture         =   "FrmExportacion.frx":102A
         Style           =   1  'Graphical
         TabIndex        =   17
         ToolTipText     =   "Realizar búsqueda según parámetros"
         Top             =   330
         Width           =   700
      End
      Begin VB.Frame FraSeleccionada 
         Caption         =   "Exportación Seleccionada"
         Height          =   2295
         Left            =   120
         TabIndex        =   37
         Top             =   2040
         Width           =   5025
         Begin VB.CommandButton CmdFichero 
            Height          =   315
            Left            =   4650
            Picture         =   "FrmExportacion.frx":15B4
            Style           =   1  'Graphical
            TabIndex        =   47
            Top             =   210
            Width           =   315
         End
         Begin VB.TextBox TxtSelCom 
            BackColor       =   &H00C0FFFF&
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   885
            Left            =   300
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   23
            Top             =   1230
            Width           =   4455
         End
         Begin VB.TextBox TxtSelTot 
            BackColor       =   &H00C0FFFF&
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   1320
            TabIndex        =   21
            Top             =   660
            Width           =   1245
         End
         Begin VB.TextBox TxtSelNom 
            BackColor       =   &H00C0FFFF&
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   1320
            TabIndex        =   20
            Top             =   240
            Width           =   3315
         End
         Begin TDBDate6Ctl.TDBDate TxtSelFec 
            Height          =   315
            Left            =   3600
            TabIndex        =   22
            Top             =   630
            Width           =   1155
            _Version        =   65536
            _ExtentX        =   2037
            _ExtentY        =   556
            Calendar        =   "FrmExportacion.frx":1B3E
            Caption         =   "FrmExportacion.frx":1C41
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            DropDown        =   "FrmExportacion.frx":1CA6
            Keys            =   "FrmExportacion.frx":1CC4
            Spin            =   "FrmExportacion.frx":1D22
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
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            Caption         =   "Comentario"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   270
            TabIndex        =   45
            Top             =   1020
            Width           =   855
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            Caption         =   "Nombre Fichero"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   150
            TabIndex        =   44
            Top             =   330
            Width           =   1155
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            Caption         =   "Fecha"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   3000
            TabIndex        =   39
            Top             =   720
            Width           =   585
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            Caption         =   "Total Facturas"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   150
            TabIndex        =   38
            Top             =   720
            Width           =   1125
         End
      End
      Begin VB.TextBox TxtConTot 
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
         Left            =   1620
         TabIndex        =   14
         Top             =   720
         Width           =   1845
      End
      Begin VB.TextBox TxtConNom 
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
         Left            =   1620
         TabIndex        =   13
         Top             =   330
         Width           =   1845
      End
      Begin TrueOleDBGrid80.TDBGrid GrdExpo 
         Bindings        =   "FrmExportacion.frx":1D4A
         Height          =   4005
         Left            =   5190
         TabIndex        =   18
         Top             =   330
         Width           =   9720
         _ExtentX        =   17145
         _ExtentY        =   7064
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Nom Fichero"
         Columns(0).DataField=   "NOMBRE_FICHERO"
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Fecha"
         Columns(1).DataField=   "FECHA"
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Tot Facturas"
         Columns(2).DataField=   "TOTAL_FACTURAS"
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "Comentario"
         Columns(3).DataField=   "COMENTARIO"
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).Caption=   "Clave"
         Columns(4).DataField=   "Clave"
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   5
         Splits(0)._UserFlags=   0
         Splits(0).RecordSelectorWidth=   503
         Splits(0)._SavedRecordSelectors=   -1  'True
         Splits(0)._GSX_SAVERECORDSELECTORS=   0
         Splits(0).DividerColor=   13160660
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=5"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
         Splits(0)._ColumnProps(4)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(5)=   "Column(1).Width=2725"
         Splits(0)._ColumnProps(6)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(7)=   "Column(1)._WidthInPix=2646"
         Splits(0)._ColumnProps(8)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(9)=   "Column(2).Width=2725"
         Splits(0)._ColumnProps(10)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(11)=   "Column(2)._WidthInPix=2646"
         Splits(0)._ColumnProps(12)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(13)=   "Column(3).Width=2725"
         Splits(0)._ColumnProps(14)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(15)=   "Column(3)._WidthInPix=2646"
         Splits(0)._ColumnProps(16)=   "Column(3).Order=4"
         Splits(0)._ColumnProps(17)=   "Column(4).Width=2725"
         Splits(0)._ColumnProps(18)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(19)=   "Column(4)._WidthInPix=2646"
         Splits(0)._ColumnProps(20)=   "Column(4).Order=5"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   0
         PrintInfos(0).Name=   "piInternal 0"
         PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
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
         _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=5,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
         _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bgcolor=&HC0DBFE&"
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
         _StyleDefs(30)  =   "Splits(0).Columns(0).Style:id=28,.parent=13"
         _StyleDefs(31)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=14"
         _StyleDefs(32)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=15"
         _StyleDefs(33)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=17"
         _StyleDefs(34)  =   "Splits(0).Columns(1).Style:id=32,.parent=13"
         _StyleDefs(35)  =   "Splits(0).Columns(1).HeadingStyle:id=29,.parent=14"
         _StyleDefs(36)  =   "Splits(0).Columns(1).FooterStyle:id=30,.parent=15"
         _StyleDefs(37)  =   "Splits(0).Columns(1).EditorStyle:id=31,.parent=17"
         _StyleDefs(38)  =   "Splits(0).Columns(2).Style:id=46,.parent=13"
         _StyleDefs(39)  =   "Splits(0).Columns(2).HeadingStyle:id=43,.parent=14"
         _StyleDefs(40)  =   "Splits(0).Columns(2).FooterStyle:id=44,.parent=15"
         _StyleDefs(41)  =   "Splits(0).Columns(2).EditorStyle:id=45,.parent=17"
         _StyleDefs(42)  =   "Splits(0).Columns(3).Style:id=50,.parent=13"
         _StyleDefs(43)  =   "Splits(0).Columns(3).HeadingStyle:id=47,.parent=14"
         _StyleDefs(44)  =   "Splits(0).Columns(3).FooterStyle:id=48,.parent=15"
         _StyleDefs(45)  =   "Splits(0).Columns(3).EditorStyle:id=49,.parent=17"
         _StyleDefs(46)  =   "Splits(0).Columns(4).Style:id=54,.parent=13"
         _StyleDefs(47)  =   "Splits(0).Columns(4).HeadingStyle:id=51,.parent=14"
         _StyleDefs(48)  =   "Splits(0).Columns(4).FooterStyle:id=52,.parent=15"
         _StyleDefs(49)  =   "Splits(0).Columns(4).EditorStyle:id=53,.parent=17"
         _StyleDefs(50)  =   "Named:id=33:Normal"
         _StyleDefs(51)  =   ":id=33,.parent=0"
         _StyleDefs(52)  =   "Named:id=34:Heading"
         _StyleDefs(53)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(54)  =   ":id=34,.wraptext=-1"
         _StyleDefs(55)  =   "Named:id=35:Footing"
         _StyleDefs(56)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(57)  =   "Named:id=36:Selected"
         _StyleDefs(58)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(59)  =   "Named:id=37:Caption"
         _StyleDefs(60)  =   ":id=37,.parent=34,.alignment=2"
         _StyleDefs(61)  =   "Named:id=38:HighlightRow"
         _StyleDefs(62)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(63)  =   "Named:id=39:EvenRow"
         _StyleDefs(64)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
         _StyleDefs(65)  =   "Named:id=40:OddRow"
         _StyleDefs(66)  =   ":id=40,.parent=33"
         _StyleDefs(67)  =   "Named:id=41:RecordSelector"
         _StyleDefs(68)  =   ":id=41,.parent=34"
         _StyleDefs(69)  =   "Named:id=42:FilterBar"
         _StyleDefs(70)  =   ":id=42,.parent=33"
      End
      Begin TDBDate6Ctl.TDBDate TxtConFecDes 
         Height          =   315
         Left            =   1620
         TabIndex        =   15
         Top             =   1080
         Width           =   1155
         _Version        =   65536
         _ExtentX        =   2037
         _ExtentY        =   556
         Calendar        =   "FrmExportacion.frx":1D60
         Caption         =   "FrmExportacion.frx":1E63
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         DropDown        =   "FrmExportacion.frx":1EC8
         Keys            =   "FrmExportacion.frx":1EE6
         Spin            =   "FrmExportacion.frx":1F44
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
         Left            =   1620
         TabIndex        =   16
         Top             =   1440
         Width           =   1155
         _Version        =   65536
         _ExtentX        =   2037
         _ExtentY        =   556
         Calendar        =   "FrmExportacion.frx":1F6C
         Caption         =   "FrmExportacion.frx":206F
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         DropDown        =   "FrmExportacion.frx":20D4
         Keys            =   "FrmExportacion.frx":20F2
         Spin            =   "FrmExportacion.frx":2150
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
      Begin VB.Label Label36 
         Alignment       =   1  'Right Justify
         Caption         =   "Fecha Hasta"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   450
         TabIndex        =   43
         Top             =   1500
         Width           =   1125
      End
      Begin VB.Label Label35 
         Alignment       =   1  'Right Justify
         Caption         =   "Fecha Desde"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   450
         TabIndex        =   42
         Top             =   1140
         Width           =   1125
      End
      Begin VB.Label Label14 
         Alignment       =   1  'Right Justify
         Caption         =   "Total Facturas"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   90
         TabIndex        =   41
         Top             =   810
         Width           =   1485
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         Caption         =   "Nombre Fichero"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   210
         TabIndex        =   40
         Top             =   420
         Width           =   1335
      End
   End
   Begin AxIDOC.scnIDOC IDOC 
      Height          =   285
      Left            =   8370
      TabIndex        =   34
      Top             =   4635
      Visible         =   0   'False
      Width           =   1275
      _ExtentX        =   2249
      _ExtentY        =   503
   End
   Begin VB.Frame FraExportacion 
      Caption         =   "Desarrollo de la Exportacion"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   675
      Left            =   7170
      TabIndex        =   30
      Top             =   3600
      Width           =   8115
      Begin MSComctlLib.ProgressBar PB 
         Height          =   285
         Left            =   1110
         TabIndex        =   31
         Top             =   240
         Width           =   3885
         _ExtentX        =   6853
         _ExtentY        =   503
         _Version        =   393216
         Appearance      =   1
      End
      Begin VB.Label LblTotal 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00808080&
         Caption         =   "0"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   195
         Left            =   5070
         TabIndex        =   33
         Top             =   300
         Width           =   735
      End
      Begin VB.Label LblNum 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00808080&
         Caption         =   "0"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   195
         Left            =   240
         TabIndex        =   32
         Top             =   300
         Width           =   795
      End
   End
   Begin VB.Frame FraRuta 
      Caption         =   "Ruta Completa"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   675
      Left            =   7170
      TabIndex        =   29
      Top             =   2850
      Width           =   8130
      Begin VB.TextBox TxtRuta 
         BackColor       =   &H00C0FFC0&
         Height          =   285
         Left            =   360
         Locked          =   -1  'True
         MaxLength       =   50
         TabIndex        =   7
         Top             =   240
         Width           =   7560
      End
   End
   Begin VB.Frame FrmTipo 
      Caption         =   "Tipo de Factura"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   675
      Left            =   7170
      TabIndex        =   28
      Top             =   60
      Width           =   3765
      Begin VB.ComboBox CmbTipo 
         BackColor       =   &H00C0FFFF&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         ItemData        =   "FrmExportacion.frx":2178
         Left            =   330
         List            =   "FrmExportacion.frx":2182
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   240
         Width           =   3075
      End
   End
   Begin VB.CommandButton CmdSalir 
      Caption         =   "Salir"
      Height          =   730
      Left            =   14535
      Picture         =   "FrmExportacion.frx":21A0
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   4290
      Width           =   730
   End
   Begin VB.Frame Frame2 
      Caption         =   "Descripcion"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   675
      Left            =   7170
      TabIndex        =   27
      Top             =   2130
      Width           =   8130
      Begin VB.TextBox TxtComentario 
         BackColor       =   &H00C0FFFF&
         Height          =   285
         Left            =   360
         MaxLength       =   50
         TabIndex        =   6
         Top             =   270
         Width           =   7515
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Nº de Facturas "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   690
      Left            =   10935
      TabIndex        =   26
      Top             =   45
      Width           =   1605
      Begin VB.TextBox TxtNumero 
         BackColor       =   &H00C0FFFF&
         Height          =   285
         Left            =   105
         TabIndex        =   1
         Top             =   270
         Width           =   1215
      End
   End
   Begin VB.CommandButton CmdExportar 
      Caption         =   "Exportar"
      Height          =   730
      Left            =   13695
      Picture         =   "FrmExportacion.frx":22EA
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   4290
      Width           =   730
   End
   Begin VB.Frame FraNomFich 
      Caption         =   "Nombre del fichero (sin extensión)"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   645
      Left            =   7170
      TabIndex        =   25
      Top             =   780
      Width           =   6435
      Begin VB.TextBox TxtNombre 
         BackColor       =   &H00C0FFFF&
         Height          =   285
         Left            =   330
         TabIndex        =   3
         Top             =   240
         Width           =   5895
      End
   End
   Begin VB.Frame FraDestino 
      Caption         =   "Seleccione Carpeta de Destino"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4485
      Left            =   240
      TabIndex        =   24
      Top             =   240
      Width           =   6645
      Begin VB.FileListBox File1 
         BackColor       =   &H00C0FFFF&
         Enabled         =   0   'False
         Height          =   3795
         Left            =   2850
         TabIndex        =   11
         Top             =   270
         Width           =   3495
      End
      Begin VB.DirListBox Dir1 
         BackColor       =   &H00C0FFFF&
         Height          =   3690
         Left            =   90
         TabIndex        =   10
         Top             =   600
         Width           =   2655
      End
      Begin VB.DriveListBox Drive1 
         BackColor       =   &H00C0FFFF&
         Height          =   315
         Left            =   150
         TabIndex        =   9
         Top             =   240
         Width           =   2655
      End
   End
   Begin MSComctlLib.ImageList Img16 
      Left            =   13050
      Top             =   3210
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   2
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FrmExportacion.frx":2874
            Key             =   "Salir"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FrmExportacion.frx":29CE
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin PixezocxLib.PixEzImage Visualizador 
      Height          =   1095
      Left            =   11730
      TabIndex        =   35
      Top             =   3960
      Visible         =   0   'False
      Width           =   1305
      _Version        =   65542
      _ExtentX        =   2302
      _ExtentY        =   1931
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
End
Attribute VB_Name = "FrmExportacion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Declare Function MessageBox Lib "user32" Alias "MessageBoxA" _
        (ByVal hwnd As Long, ByVal lpText As String, _
        ByVal lpCaption As String, ByVal wType As Long) As Long
Dim p As Double

Private Sub AdoExpo_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
On Error Resume Next
    TxtSelNom = AdoExpo.Recordset.Fields("NOMBRE_FICHERO")
    TxtSelTot = AdoExpo.Recordset.Fields("TOTAL_FACTURAS")
    TxtSelFec = AdoExpo.Recordset.Fields("FECHA")
    TxtSelCom = AdoExpo.Recordset.Fields("COMENTARIO")
End Sub

Private Sub CmdBuscar_Click()
 Dim Sql            As String
        
    If CmbTipo.ListIndex = -1 Then
        MsgBox "Seleccione el Tipo de Facturas que desea ReExportar", vbInformation, "Seleccione Tipo"
        CmbTipo.SetFocus
        Exit Sub
    End If
    If CmbTipo.List(CmbTipo.ListIndex) = "Mantenimiento" Then
        Sql = "SELECT * FROM EXPORTACIONES_MANTENIMIENTO WHERE "
    Else
        Sql = "SELECT * FROM EXPORTACIONES_SINIESTRO WHERE "
    End If
    Sql = Sql & "IDEXPORTACION <> -2"
    If TxtConNom <> "" Then Sql = Sql & "AND NOMBRE_FICHERO LIKE '%" & TxtConNom & "%' "
    If TxtConTot <> "" Then Sql = Sql & "AND TOTAL_FACTURAS=" & TxtConTot & " "
    If Not TxtConFecDes.ValueIsNull Then Sql = Sql & "AND FECHA >='" & TxtConFecDes & "' "
    If Not TxtConFecHas.ValueIsNull Then Sql = Sql & "AND FECHA <='" & TxtConFecHas & "'"
    AdoExpo.RecordSource = Sql
    AdoExpo.Refresh
    
End Sub

Private Sub CmdExportar_Click()
Dim Rs As New ADODB.Recordset
Dim Sql As String

    On Error Resume Next
    Open App.Path & "\config.cfg" For Output As #1
    Print #1, Drive1.Drive
    Print #1, Dir1.Path
    Close (1)
    On Error GoTo 0


'Comprobamos que todos los Dastos de la exportación sean correctos
 If Dir1.ListIndex = 0 Then
    MsgBox "Debe indicar una Carpeta de Destino para la exportación", vbInformation, "Seleccione Carpeta"
    Dir1.SetFocus
    Exit Sub
 ElseIf CmbTipo.ListIndex = -1 Then
    MsgBox "Debe Seleccionar el tipo de las Facturas a exportar", vbInformation, "Seleccione Tipo de Factura"
    CmbTipo.SetFocus
    Exit Sub
 ElseIf TxtNombre = "" Then
    MsgBox "Debe Introducir el Nombre del Fichero de exportación", vbInformation, "Introduzca Nombre de Fichero"
    TxtNombre.SetFocus
    Exit Sub
 ElseIf TxtComentario = "" Then
    MsgBox "Debe Introducir descripción del Fichero de Exportación", vbInformation, "Introduzca Descripción"
    TxtComentario.SetFocus
    Exit Sub
 ElseIf TxtNumero <> "" And Not IsNumeric(TxtNumero) Then
    MsgBox "El valor introducido para número de facturas es incorrecto", vbInformation, "Introduzca Número de Facturas correcto"
    ObjHerramientas.SubFocoACaja TxtNumero
    Exit Sub
 ElseIf NombreExistente Then
    If MsgBox("Existe un Fichero con ese Nombre, si Acepta sobreescribira sobre el existente", vbOKCancel + vbExclamation, "Existe un fichero con ese nombre") = vbCancel Then
        ObjHerramientas.SubFocoACaja TxtNumero
        Exit Sub
    End If
 End If
If IsNull(TxtFechaEnvio) Then
    MsgBox ("Por favor, rellene el campo Fecha de Envio, es un campo obligatorio")
    TxtFechaEnvio.SetFocus
    Exit Sub
End If
If TxtFacInc = "" Then
    MsgBox ("Por favor, rellene el campo Nº de Facturas con Incidencia, es un campo obligatorio")
    TxtFacInc.SetFocus
    Exit Sub
End If
'Lanzamos la Exportacion
CmdSalir.Enabled = False
If CmbTipo.List(CmbTipo.ListIndex) = "Mantenimiento" Then
    Sql = "SELECT COUNT(*) AS CUENTA FROM FACTURAS_MANTENIMIENTO INNER JOIN TIF ON FACTURAS_MANTENIMIENTO.IDFACTURA = TIF.IDFACTURA WHERE (FACTURAS_MANTENIMIENTO.CLAVE = '" & txtClaveFichero & "') AND ( TIF.IDObj is null)"
    Rs.Open Sql, Cn, 3, 1
    If Rs(0) = 0 Then
        ExportarMantenimiento
    Else
        MsgBox ("Existen imagenes que no se pueden exportar, por favor intentelo más tarde")
    End If
    Rs.Close
Else
    Sql = "SELECT COUNT(*) AS CUENTA FROM FACTURAS_SINIESTRO INNER JOIN TIF ON FACTURAS_SINIESTRO.IDFACTURA = TIF.IDFACTURA WHERE (FACTURAS_SINIESTRO.CLAVE = '" & txtClaveFichero & "') AND ( TIF.IDObj is null)"
    Rs.Open Sql, Cn, 3, 1
    If Rs(0) = 0 Then
        ExportarSiniestro
    Else
        MsgBox ("Existen imagenes que no se pueden exportar, por favor intentelo más tarde")
    End If
    Rs.Close
End If
End Sub

Private Function NombreExistente() As Boolean
 Dim I              As Integer
 
    If File1.ListCount = 0 Then Exit Function
    For I = 0 To File1.ListCount - 1
        If File1.List(I) = Trim(TxtNombre) & ".txt" Then
            NombreExistente = True
            Exit Function
        End If
    Next I
    
End Function

Private Sub CmdFichero_Click()
    On Error Resume Next
    cd.filename = TxtSelNom
    
    cd.CancelError = False
    cd.ShowOpen
    If Err.Number <> 32755 Then
        TxtSelNom = cd.filename
    End If
salir:
End Sub

Private Sub CmdRecuentoTif_Click(Index As Integer)
    If txtClaveFichero.text = "" Then
        MsgBox ("Por favor, introduzca la Clave del fichero en el campo Clave de Fichero")
    Else
        ClaveF = txtClaveFichero.text
        FrmFicSinIndex.Show 1
    End If
End Sub

Private Sub CmdReExportar_Click()
 Dim ReExportar As Boolean
'Comprobamos que todos los Dastos de la exportación sean correctos
 If Dir1.ListIndex = 0 Then
    MsgBox "Debe indicar una Carpeta de Destino para la exportación", vbInformation, "Seleccione Carpeta"
    Dir1.SetFocus
    Exit Sub
 ElseIf CmbTipo.ListIndex = -1 Then
    MsgBox "Debe Seleccionar el tipo de las Facturas a exportar", vbInformation, "Seleccione Tipo de Factura"
    CmbTipo.SetFocus
    Exit Sub
 ElseIf TxtNombre = "" Then
    MsgBox "Debe Introducir el Nombre del Fichero de exportación", vbInformation, "Introduzca Nombre de Fichero"
    TxtNombre.SetFocus
    Exit Sub
 ElseIf TxtComentario = "" Then
    MsgBox "Debe Introducir descripción del Fichero de Exportación", vbInformation, "Introduzca Descripción"
    TxtComentario.SetFocus
    Exit Sub
 ElseIf TxtNumero <> "" And Not IsNumeric(TxtNumero) Then
    MsgBox "El valor introducido para número de facturas es incorrecto", vbInformation, "Introduzca Número de Facturas correcto"
    ObjHerramientas.SubFocoACaja TxtNumero
    Exit Sub
 ElseIf NombreExistente Then
    If MsgBox("Existe un Fichero con ese Nombre, si Acepta sobreescribira sobre el existente", vbOKCancel + vbExclamation, "Existe un fichero con ese nombre") = vbCancel Then
        ObjHerramientas.SubFocoACaja TxtNumero
        Exit Sub
    End If
 ElseIf TxtSelNom = "" Then
    MsgBox "Debe seleccionar la Exportación que desea Repetir", vbInformation, "Seleccione Exportacion"
    Exit Sub
 End If
 
    If MsgBox("¿Confirma la ReExportacion de la realizada el" & TxtSelFec & " en el fichero con Nombre: " & TxtSelNom & "?", vbQuestion + vbYesNo, "Confirmación de ReExportación") = vbYes Then
        'Lanzamos la Exportación
        CmdSalir.Enabled = False
        ReExportar = True
        If CmbTipo.List(CmbTipo.ListIndex) = "Mantenimiento" Then
            ExportarMantenimiento ReExportar
        Else
            ExportarSiniestro ReExportar
        End If
    End If
End Sub

Private Sub CmdSalir_Click()
    Unload Me
End Sub

Private Sub Command1_Click()

End Sub

Private Sub Dir1_Change()
    On Error Resume Next
    File1.Path = Dir1.Path
    TxtRuta = Dir1.Path
    If right(TxtRuta, 1) <> "\" Then TxtRuta = TxtRuta & "\"
    TxtRuta = TxtRuta & TxtNombre & ".txt"
    
    RutaExcel = Dir1.Path
    If right(RutaExcel, 1) <> "\" Then RutaExcel = RutaExcel & "\"
    TxtComentario.text = Replace(Mid(RutaExcel, InStrRev(left(RutaExcel, Len(RutaExcel) - 1), "\") + 1), "\", "")
End Sub

Private Sub Drive1_Change()
    On Error Resume Next
    Dir1.Path = Drive1.Drive
End Sub


Private Sub File1_Click()
    On Error Resume Next
End Sub

Private Sub Form_Load()
    Dim ren As String
    AdoExpo.ConnectionString = CadenaConexion
    CmdSalir.Picture = Img16.ListImages("Salir").Picture
    On Error Resume Next
    Open App.Path & "\config.cfg" For Input As #1
    Line Input #1, ren
    If ren <> "" Then Drive1.Drive = ren
    Line Input #1, ren
    If ren <> "" Then Dir1.Path = ren
    Close (1)
    On Error GoTo 0
    IDOC.CadenaConexion = CadenaConexion
    IDOC.CargarVolumenes
    'Establecemos la forma del Grid de Exportaciones
    GrdExpo.Columns(0).width = 2000
    GrdExpo.Columns(1).width = 1000
    GrdExpo.Columns(2).width = 1000
    GrdExpo.Columns(3).width = 3500
End Sub

Private Sub ExportarMantenimiento(Optional ReExportacion As Boolean)
On Error Resume Next
 Dim Sql            As String
 Dim RsCab          As ADODB.Recordset
 Dim RsDet          As ADODB.Recordset
 Dim Ruta           As String
 Dim Fich           As Integer
 Dim NumLineas      As Double
 Dim NumFacturas    As Double
 Dim ImpTotal       As Double
 Dim MinimoId       As Double
 Dim MaximoId       As Double
 Dim Tope           As Double
 Dim IdExpor        As Double
 Dim I              As Integer
 Dim Camino         As String
 
    p = 0
    
    Set RsCab = New ADODB.Recordset
    If ReExportacion = True Then
        'Vamos a repetir una exportación
        Sql = "SELECT * FROM FACTURAS_MANTENIMIENTO WHERE RECHAZADA='N' AND IDFACTURA >=" & AdoExpo.Recordset.Fields("MINIMO_ID") & " " & _
              "AND IDFACTURA <=" & AdoExpo.Recordset.Fields("MAXIMO_ID")
    Else
        'Comprobamos que hay Facturas que exportar
        Sql = "SELECT MAXIMO_ID FROM EXPORTACIONES_MANTENIMIENTO where CLAVE='" & txtClaveFichero & "'"""
        RsCab.Open Sql, Cn, adOpenStatic, adLockReadOnly
        If RsCab.EOF Then
            Sql = "SELECT * FROM FACTURAS_MANTENIMIENTO WHERE RECHAZADA='N'  AND CLAVE='" & txtClaveFichero & "'"
        Else
        Sql = "SELECT * FROM FACTURAS_MANTENIMIENTO WHERE RECHAZADA='N' AND IDFACTURA > " & _
        "(SELECT MAX(MAXIMO_ID) FROM EXPORTACIONES_MANTENIMIENTO)  AND CLAVE='" & txtClaveFichero & "'"
        End If
        RsCab.Close
    End If
    RsCab.Open Sql, Cn, adOpenStatic, adLockReadOnly
    If RsCab.EOF Then
        'No hay facturas a exportar
        MsgBox "No hay Facturas a exportar, las existentes ya han sido exportadas", vbInformation, "No hay facturas a exportar"
        CmdSalir.Enabled = True
        Exit Sub
    End If
 'Creamos el Fichero de Exportacion
    Ruta = Dir1.Path
    If right(Ruta, 1) <> "\" Then Ruta = Ruta & "\"
    Fich = FreeFile
    Open Ruta & Trim(TxtNombre) & ".txt" For Output As #Fich
 'Inicializamos los contadores
    If TxtNumero = "" Then
        LblTotal.Caption = RsCab.RecordCount
        PB.Max = RsCab.RecordCount
        PB.value = 0
        Tope = 0
        LblTotal.Refresh
    Else
        If RsCab.RecordCount < Val(TxtNumero) Then
            LblTotal.Caption = RsCab.RecordCount
        Else
            LblTotal.Caption = TxtNumero
        End If
        Tope = CDbl(TxtNumero)
        PB.value = 0
        PB.Max = Tope
        LblTotal.Refresh
    End If
    
  'Creamos el inicio del Fichero
  ' Modificacion 20/09/06 Incluir clave fichero antes de descripcion de 12 posiciones y dejar descripcion a 18
  Print #Fich, "00" & "B78872173" & Replace(Date, "/", "") & FormatCad(txtClaveFichero.text, 12) & FormatCad(TxtComentario, 18) & "EURMA"
  NumLineas = 1
  'Nos recorremos la factura y realizamos 2 tareas:
            '1.- Creamos las lineas correspondientes en el fichero de exportación.
            '2.- Copiamos el pdf a la carpeta de destino de la exportación.
                             
   Set RsDet = New ADODB.Recordset
   MinimoId = RsCab.Fields("IDFACTURA")
   NumFacturas = 0
   ImpTotal = 0
    Dim Matricula As String
   While Not RsCab.EOF
    'Introducimos en el fichero la cabecera de Factura

        If Not IsNull(RsCab.Fields("MATRICULA")) Then
            Matricula = RsCab.Fields("MATRICULA")
        Else
            Matricula = "        "
        End If
        Dim diarecep As Date
        diarecep = IIf(IsNull(RsCab.Fields("FECHARECEPCION")), Date, RsCab.Fields("FECHARECEPCION"))
        If IsNull(RsCab.Fields("FECHARECEPCION")) Then
            diarecep = "        "
            Print #Fich, "01" & FormatCad(RsCab.Fields("NUM_AUTORIZACION"), 15) & Replace(RsCab.Fields("FECHA"), "/", "") & _
                         FormatCad(RsCab.Fields("NUM_FACTURA"), 15) & FormatCad(RsCab.Fields("DESCRIPCION"), 30) & _
                         FormatNum(RsCab.Fields("IVA"), 15) & FormatNum(RsCab.Fields("BASE"), 15) & _
                         FormatNum(RsCab.Fields("DTO"), 15) & FormatNum(RsCab.Fields("IMPORTE_IVA"), 15) & _
                         FormatNum(RsCab.Fields("TOTAL"), 15) & FormatCad(RsCab.Fields("NIF"), 9) & "        " & FormatCad(Matricula, 8) & RsCab.Fields("CRITERIOCAJA")
        
        Else
            Print #Fich, "01" & FormatCad(RsCab.Fields("NUM_AUTORIZACION"), 15) & Replace(RsCab.Fields("FECHA"), "/", "") & _
                         FormatCad(RsCab.Fields("NUM_FACTURA"), 15) & FormatCad(RsCab.Fields("DESCRIPCION"), 30) & _
                         FormatNum(RsCab.Fields("IVA"), 15) & FormatNum(RsCab.Fields("BASE"), 15) & _
                         FormatNum(RsCab.Fields("DTO"), 15) & FormatNum(RsCab.Fields("IMPORTE_IVA"), 15) & _
                         FormatNum(RsCab.Fields("TOTAL"), 15) & FormatCad(RsCab.Fields("NIF"), 9) & Replace(diarecep, "/", "") & FormatCad(Matricula, 8) & RsCab.Fields("CRITERIOCAJA")
        End If
'    Print #Fich, "01" & FormatCad(RsCab.Fields("NUM_AUTORIZACION"), 15) & Replace(RsCab.Fields("FECHA"), "/", "") & _
'                 FormatCad(RsCab.Fields("NUM_FACTURA"), 15) & FormatCad(RsCab.Fields("DESCRIPCION"), 30) & _
'                 FormatNum(RsCab.Fields("IVA"), 15) & FormatNum(RsCab.Fields("BASE"), 15) & _
'                 FormatNum(RsCab.Fields("DTO"), 15) & FormatNum(RsCab.Fields("IMPORTE_IVA"), 15) & _
'                 FormatNum(RsCab.Fields("TOTAL"), 15) & FormatCad(RsCab.Fields("NIF"), 9) & Replace(RsCab.Fields("FECHARECEPCION"), "/", "") & FormatCad(Matricula, 8)
'        NumLineas = NumLineas + 1

        'Abrimos el Recordset con los detalles de la Factura
        Sql = "SELECT * FROM DETALLES_MANTENIMIENTO WHERE IDFACTURA=" & RsCab.Fields("IDFACTURA")
        RsDet.Open Sql, Cn, adOpenStatic, adLockReadOnly
        While Not RsDet.EOF
            'Introducimos en el fichero cada Detalle
            Print #Fich, "02" & FormatCad(RsDet.Fields("NUM_AUTORIZACION"), 15) & _
                         FormatNumCierre(RsDet.Fields("COD_DESGLOSE"), 15) & _
                         FormatCad(RsDet.Fields("DESCRIPCION"), 30) & _
                         FormatNum(RsDet.Fields("DTO"), 15) & _
                         FormatNum(RsDet.Fields("BASE"), 15) & _
                         FormatNum(0, 10) & _
                         FormatNum(0, 15) & _
                         FormatNum(0, 15) & _
                         FormatNum(0, 15) & _
                         FormatNum(0, 15) & _
                         FormatNum(0, 15)
            NumLineas = NumLineas + 1
            RsDet.MoveNext
        Wend
        RsDet.Close
    'Introducimos el Fin de Factura
     Print #Fich, "91"
     NumLineas = NumLineas + 1
     '**************************************************************************************************
     '                 CONVERTIMOS A PDF EL TIF Y COPIAMOS A RUTA DE DESTINO
          Camino = ""
          For I = 1 To IDOC.PaginasUD("VOL_MANTENIMIENTOS", RsCab.Fields("IDFACTURA").value)
             Camino = Camino & " " & Chr(34) & IDOC.ImagenObjeto("VOL_MANTENIMIENTOS", RsCab.Fields("IDFACTURA"), I) & Chr(34)
           
          Next I
          Visualizador.ImageFileName = Camino
          Visualizador.SaveFileName = Ruta & Replace(RsCab.Fields("NUM_AUTORIZACION"), "/", "-") & ".pdf"
          'Visualizador.SaveFileName = Ruta & RsCab.Fields("NIF") & "_" & Replace(RsCab.Fields("NUM_FACTURA"), "/", "-") & "_" & NumFacturas & ".pdf" ' Set name for file"
          Visualizador.SaveFlag = 0                    ' Set to insert into existing file
          Visualizador.SaveMultipage = 1               ' Set to multipage file
          Visualizador.SaveOrientation = 1             ' Save the file in landscape
          Visualizador.SavePackaging = &H100000        ' Save as PDF file
          Visualizador.SaveRangeMode = 0
          Visualizador.SavePages
          Visualizador.ImageFileName = ""
     '**************************************************************************************************
     NumFacturas = NumFacturas + 1
     LblNum.Caption = NumFacturas
     LblNum.Refresh
     PB.value = NumFacturas
     PB.Refresh
     ImpTotal = ImpTotal + RsCab.Fields("TOTAL")
     MaximoId = RsCab.Fields("IDFACTURA")
     If Tope <> 0 Then
        'Si hay numero de Facturas fijado comprobamos si hemos llegado al mismo
        If Tope = NumFacturas Then GoTo Finalizar
     End If
    RsCab.MoveNext
   Wend
   
Finalizar:
   'Introducimos Fin de Fichero
   NumLineas = NumLineas + 1
   Print #Fich, "90" & FormatNumCierre(NumLineas, 15) & FormatNumCierre(NumFacturas, 15) & FormatNum(ImpTotal, 20)
  RsCab.Close
  If ReExportacion = False Then
    'Registramos la exportación en la BD
    IdExpor = ObjHerramientas.FunAutoNumerico("EXPORTACIONES_MANTENIMIENTO")
    While IdExpor = -1
        IdExpor = ObjHerramientas.FunAutoNumerico("EXPORTACIONES_MANTENIMIENTO")
    Wend
        Sql = "INSERT INTO EXPORTACIONES_MANTENIMIENTO (IDEXPORTACION,MINIMO_ID,MAXIMO_ID,TOTAL_FACTURAS,NOMBRE_FICHERO,FECHA,COMENTARIO) " & _
                "VALUES (" & IdExpor & "," & MinimoId & "," & MaximoId & "," & NumFacturas & ",'" & Ruta & Trim(TxtNombre) & ".txt" & "','" & _
                Date & "','" & TxtComentario & "')"
        Cn.Execute Sql
  End If
  '********* Exportamos las facturas rechazadas ***************************
  ExportarRechazadasMantenimiento MinimoId, MaximoId, Ruta
  '************************************************************************
  Set RsCab = Nothing
  Set RsDet = Nothing
  Close Fich
  
  'GENERAMOS EL INFORME CON LOS DATOS DE LA ENTREGA
  Dim Rs As New ADODB.Recordset
  Tipo = "Mantenimiento"
  Entrega = TxtComentario
    Lon = InStr(Entrega, "_")
    LonTotal = Len(Entrega)
    Entrega = right(Entrega, (LonTotal - Lon))
    If InStr(Entrega, "_") Then
        Lon = InStr(Entrega, "_")
        LonTotal = Len(Entrega)
        Entrega = left(Entrega, Lon - 1)
    End If
    Clave = txtClaveFichero
    FechaEnvio = TxtFechaEnvio.text
    Sql = "SELECT MAX(FECHA_INDEXACION) AS FECHA_REALIZACION FROM FACTURAS_MANTENIMIENTO WHERE CLAVE='" & Clave & "'"
    Rs.Open "SELECT MAX(FECHA_INDEXACION) AS FECHA_REALIZACION FROM FACTURAS_MANTENIMIENTO WHERE CLAVE='" & Clave & "'", Cn, 3, 1
        FechaRealizacion = Rs!FECHA_REALIZACION
    Rs.Close
    
    Sql = "SELECT COUNT(*) AS TOTFAC FROM FACTURAS_MANTENIMIENTO WHERE CLAVE='" & Clave & "' AND RECHAZADA='N'"
    Rs.Open "SELECT COUNT(*) AS TOTFAC FROM FACTURAS_MANTENIMIENTO WHERE CLAVE='" & Clave & "' AND RECHAZADA='N'", Cn, 3, 1
        TotFac = Rs!TotFac
    Rs.Close
    
    Sql = "SELECT COUNT(*) AS FacRev FROM E_OBJE00 INNER JOIN FACTURAS_MANTENIMIENTO ON E_OBJE00.IDFICHA = FACTURAS_MANTENIMIENTO.IDFACTURA" & _
                 " WHERE     (FACTURAS_MANTENIMIENTO.CLAVE = '" & Clave & "') and e_obje00.idtbl=1"
    
    Rs.Open "SELECT COUNT(*) AS FacRev FROM E_OBJE00 INNER JOIN FACTURAS_MANTENIMIENTO ON E_OBJE00.IDFICHA = FACTURAS_MANTENIMIENTO.IDFACTURA" & _
                 " WHERE     (FACTURAS_MANTENIMIENTO.CLAVE = '" & Clave & "') and e_obje00.idtbl=1", Cn, 3, 1
      FacRev = Rs!FacRev
    Rs.Close
      
    Rs.Open "SELECT COUNT(*) AS ImaFacRech FROM E_OBJE00 INNER JOIN FACTURAS_MANTENIMIENTO ON E_OBJE00.IDFICHA = FACTURAS_MANTENIMIENTO.IDFACTURA" & _
                 " WHERE     (FACTURAS_MANTENIMIENTO.CLAVE = '" & Clave & "') AND RECHAZADA='S' and e_obje00.idtbl=1", Cn, 3, 1
        ImaFacRech = Rs!ImaFacRech
    Rs.Close

    Rs.Open "SELECT COUNT(*) AS FacRech FROM  FACTURAS_MANTENIMIENTO" & _
                 " WHERE     (FACTURAS_MANTENIMIENTO.CLAVE = '" & Clave & "') AND RECHAZADA='S'", Cn, 3, 1
        FacRech = Rs!FacRech
    Rs.Close

  FacInc = TxtFacInc
  
  Rs.Open "SELECT idobj  FROM E_OBJE00 INNER JOIN FACTURAS_MANTENIMIENTO ON E_OBJE00.IDFICHA = FACTURAS_MANTENIMIENTO.IDFACTURA" & _
             " WHERE     (FACTURAS_MANTENIMIENTO.CLAVE = '" & Clave & "') and e_obje00.idtbl=1", Cn, 3, 1
    IdFicher = Rs!IdObj
  Rs.Close
  
  Rs.Open "select * from tif where idobj=" & IdFicher
    RutaFich = Rs!RutaOrigen
  Rs.Close
  
    RutaFich = Mid(RutaFich, 1, Len(RutaFich) - 1)
'    p = InStrRev(RutaFich, "\") + 1
'    RutaFich = Mid(RutaFich, 1, p - 1)
    
  
  Rs.Open "select count(*) as FacIndexadas from tif where rutaorigen LIKE'" & RutaFich & "%'", Cn, 3, 1
    FacIndexadas = Rs!FacIndexadas
  Rs.Close
  
  Rs.Open "select count(*) as factras from tif where rutaorigen LIKE '" & RutaFich & "%' and estado='I'", Cn, 3, 1
    FacTras = Rs!FacTras - 1
    FacTras = FacTras - FacInc
  Rs.Close
  
  On Error GoTo 0
  GenerarExcel
  
  Cn.Execute "update facturas_mantenimiento set exportado='S' where clave='" & Clave & "'"
  Cn.Execute "update facturas_mantenimiento set FECHA_ENVIO='" & TxtFechaEnvio.text & "' where clave='" & Clave & "'"
  Cn.Execute "update facturas_mantenimiento set FacInc='" & TxtFacInc.text & "' where clave='" & Clave & "'"
  
  MsgBox "La Exportación ha sido realizada con éxito", vbInformation, "Exportación Terminada"
  CmdSalir.Enabled = True
End Sub

Private Sub ExportarSiniestro(Optional ReExportacion As Boolean)
'On Error Resume Next
 Dim Sql            As String
 Dim RsCab          As ADODB.Recordset
 Dim RsDet          As ADODB.Recordset
 Dim Ruta           As String
 Dim Fich           As Integer
 Dim NumLineas      As Double
 Dim NumFacturas    As Double
 Dim ImpTotal       As Double
 Dim MinimoId       As Double
 Dim MaximoId       As Double
 Dim Tope           As Double
 Dim IdExpor        As Double
 Dim Camino         As String
 Dim I              As Integer
 Dim Mo             As Double
 Dim DtoMo          As Double
 Dim CadDtoMo       As String
 Dim BaseMo         As Double
 Dim NumHoras       As Double
 Dim SumaPiezas     As Double
 Dim DtoPiezas      As Double
 Dim CadDtoPiezas   As String
 Dim BasePiezas     As Double
 Dim Reparacion     As Double
 Dim BaseReparacion As Double
 Dim DtoReparacion  As Double
 Dim Autorizacion   As String
 Dim CodDesglose    As String
 Dim Descripcion    As String
 Dim istbase        As Double
 p = 0
 I2PDF_License "IPD-NMCZ-NVRZN-BB07EK-KVV2QFC"
Dim errorDLL(300) As Byte
Dim errorText As String
    
    Set RsCab = New ADODB.Recordset
    If ReExportacion = True Then
        'Vamos a repetir una exportación
        Sql = "SELECT * FROM FACTURAS_SINIESTRO WHERE RECHAZADA='N' AND CLAVE='" & AdoExpo.Recordset.Fields("CLAVE") & "'"
    Else
        Sql = "SELECT * FROM FACTURAS_SINIESTRO WHERE RECHAZADA='N'and CLAVE='" & txtClaveFichero & "'"
'        'Comprobamos que hay Facturas que exportar
'        Sql = "SELECT MAXIMO_ID FROM EXPORTACIONES_SINIESTRO"
'        RsCab.Open Sql, Cn, adOpenStatic, adLockReadOnly
'        If RsCab.EOF Then
'        Else
'            Sql = "SELECT * FROM FACTURAS_SINIESTRO WHERE RECHAZADA='N' AND CLAVE='" & txtClaveFichero & "'"
''            Sql = "SELECT * FROM FACTURAS_SINIESTRO WHERE RECHAZADA='N' AND IDFACTURA > " & _
''              "(SELECT MAX(MAXIMO_ID) FROM EXPORTACIONES_SINIESTRO) and CLAVE='" & txtClaveFichero & "'"
'        End If
'        RsCab.Close
    End If
    RsCab.Open Sql, Cn, adOpenStatic, adLockReadOnly
    If RsCab.EOF Then
        'No hay facturas a exportar
        MsgBox "No hay Facturas a exportar, las existentes ya han sido exportadas", vbInformation, "No hay facturas a exportar"
        CmdSalir.Enabled = True
        Exit Sub
    End If
 'Creamos el Fichero de Exportacion
    Fich = FreeFile
    If ReExportacion = False Then
        Ruta = Dir1.Path
        If right(Ruta, 1) <> "\" Then Ruta = Ruta & "\"
        Open Ruta & Trim(TxtNombre) & ".txt" For Output As #Fich
    Else
        Open TxtSelNom.text For Output As #Fich
        Ruta = Mid(TxtSelNom, 1, InStrRev(TxtSelNom, "\"))
    End If
 'Inicializamos los contadores
    If TxtNumero = "" Then
        LblTotal.Caption = RsCab.RecordCount
        PB.Max = RsCab.RecordCount
        PB.value = 0
        Tope = 0
        LblTotal.Refresh
    Else
        If RsCab.RecordCount < Val(TxtNumero) Then
            LblTotal.Caption = RsCab.RecordCount
        Else
            LblTotal.Caption = TxtNumero
        End If
        Tope = CDbl(TxtNumero)
        PB.value = 0
        PB.Max = Tope
        LblTotal.Refresh
    End If
    
  'Creamos el inicio del Fichero
  Print #Fich, "00" & "B78872173" & Replace(Date, "/", "") & FormatCad(txtClaveFichero, 12) & FormatCad(TxtComentario, 18) & "EURSI"
  NumLineas = 1
  'Nos recorremos la factura y realiamos 2 tareas:
            '1.- Creamos las lineas correspondientes en el fichero de exportación.
            '2.- Copiamos el pdf a la carpeta de destino de la exportación.
                    
   Set RsDet = New ADODB.Recordset
   MinimoId = RsCab.Fields("IDFACTURA")
   NumFacturas = 0
   ImpTotal = 0
   Dim diarecep As Date
   Dim Matricula As String
   
   While Not RsCab.EOF
    If Not IsNull(RsCab.Fields("MATRICULA")) Then
        Matricula = RsCab.Fields("MATRICULA")
    Else
        Matricula = "        "
    End If
    istbase = Int(RsCab.Fields("BASE") * (100 - RsCab.Fields("DTO")) + 0.5) / 100
    'Introducimos en el fichero la cabecera de Factura
    'diarecep = RsCab.Fields("FECHARECEPCION") & ""
    diarecep = IIf(IsNull(RsCab.Fields("FECHARECEPCION")), Date, RsCab.Fields("FECHARECEPCION"))
    Print #Fich, "01" & FormatCad(RsCab.Fields("NUM_AUTORIZACION"), 15) & Replace(RsCab.Fields("FECHA"), "/", "") & _
                 FormatCad(RsCab.Fields("NUM_FACTURA"), 15) & FormatCad(RsCab.Fields("DESCRIPCION"), 30) & _
                 FormatNum(RsCab.Fields("IVA"), 15) & FormatNum(istbase, 15) & _
                 FormatNum(RsCab.Fields("DTO"), 15) & FormatNum(RsCab.Fields("IMPORTE_IVA"), 15) & _
                 FormatNum(RsCab.Fields("TOTAL"), 15) & FormatCad(RsCab.Fields("NIF"), 9) & Replace(diarecep, "/", "") & _
                 FormatCad(Matricula, 8) & RsCab.Fields("CRITERIOCAJA")
        NumLineas = NumLineas + 1
        'Abrimos el Recordset con los detalles de la Factura
        Sql = "SELECT * FROM DETALLES_SINIESTRO WHERE IDFACTURA=" & RsCab.Fields("IDFACTURA")
        RsDet.Open Sql, Cn, adOpenStatic, adLockReadOnly
        If Not RsDet.EOF Then
            Autorizacion = FormatCad(RsDet.Fields("NUM_AUTORIZACION"), 15)
            CodDesglose = FormatNumCierre(RsDet.Fields("COD_DESGLOSE"), 15)
            Descripcion = FormatCad(RsDet.Fields("DESCRIPCION"), 30)
        End If
        RsDet.Close
        
        '*** 1.- Calculamos la linea de MANO DE OBRA ***
        Mo = 0
        DtoMo = 0
        NumHoras = 0
        BaseMo = 0
        Sql = "SELECT * FROM DETALLES_SINIESTRO WHERE MANO_OBRA <> 0 AND IDFACTURA=" & RsCab.Fields("IDFACTURA")
        RsDet.Open Sql, Cn, adOpenStatic, adLockReadOnly
        While Not RsDet.EOF
            BaseMo = BaseMo + RsDet.Fields("BASE")
            NumHoras = NumHoras + RsDet.Fields("HORAS")
            DtoMo = RsDet.Fields("DTO_MANO_OBRA")
            Mo = RsDet.Fields("MANO_OBRA")
            RsDet.MoveNext
        Wend
        RsDet.Close
        
        '*** Escribimos las lineas en el fichero ***
        If BaseMo <> 0 Then
            CadDtoMo = FormatNum(DtoMo, 15)
            Print #Fich, "02" & Autorizacion & CodDesglose & Descripcion & _
                            CadDtoMo & _
                            FormatNum(BaseMo, 15) & _
                            FormatNum(NumHoras, 10) & _
                            FormatNum(Mo, 15) & _
                            CadDtoMo & _
                            FormatNum(0, 15) & _
                            FormatNum(0, 15) & _
                            FormatNum(0, 15)
            NumLineas = NumLineas + 1
        End If
        '*** 2.- Calculamos la linea de PIEZAS  ***
        SumaPiezas = 0
        DtoPiezas = 0
        BasePiezas = 0
        Sql = "SELECT * FROM DETALLES_SINIESTRO WHERE PIEZAS <> 0 AND IDFACTURA=" & RsCab.Fields("IDFACTURA")
        RsDet.Open Sql, Cn, adOpenStatic, adLockReadOnly
        While Not RsDet.EOF
            SumaPiezas = SumaPiezas + (RsDet.Fields("PIEZAS") * RsDet.Fields("NUM_PIEZAS"))
            BasePiezas = BasePiezas + RsDet.Fields("BASE")
            DtoPiezas = RsDet.Fields("DTO_PIEZAS")
            RsDet.MoveNext
        Wend
        RsDet.Close
        '*** Escribimos las lineas en el fichero ***
        If SumaPiezas <> 0 Then
            CadDtoPiezas = FormatNum(DtoPiezas, 15)
            Print #Fich, "02" & Autorizacion & CodDesglose & Descripcion & _
                            CadDtoPiezas & _
                            FormatNum(BasePiezas, 15) & _
                            FormatNum(0, 10) & _
                            FormatNum(0, 15) & _
                            FormatNum(0, 15) & _
                            FormatNum(SumaPiezas, 15) & _
                            CadDtoPiezas & _
                            FormatNum(0, 15)
             NumLineas = NumLineas + 1
        End If
        '*** 3.- Calculamos la linea de REPARACION  ***
        Reparacion = 0
        DtoReparacion = 0
        BaseReparacion = 0
        Sql = "SELECT * FROM DETALLES_SINIESTRO WHERE REPARACION <> 0 AND IDFACTURA=" & RsCab.Fields("IDFACTURA")
        RsDet.Open Sql, Cn, adOpenStatic, adLockReadOnly
        While Not RsDet.EOF
            BaseReparacion = BaseReparacion + RsDet.Fields("BASE")
            Reparacion = Reparacion + RsDet.Fields("REPARACION")
            DtoReparacion = RsDet.Fields("DTO")
            RsDet.MoveNext
        Wend
        RsDet.Close
        '*** Escribimos las lineas en el fichero ***
        If Reparacion <> 0 Then
            Print #Fich, "02" & Autorizacion & CodDesglose & Descripcion & _
                            FormatNum(BaseReparacion, 15) & _
                            FormatNum(0, 15) & _
                            FormatNum(0, 10) & _
                            FormatNum(0, 15) & _
                            FormatNum(0, 15) & _
                            FormatNum(0, 15) & _
                            FormatNum(0, 15) & _
                            FormatNum(Reparacion, 15)
            NumLineas = NumLineas + 1
        End If
     'Introducimos el fin de Factura
     Print #Fich, "91"
     NumLineas = NumLineas + 1
     '**************************************************************************************************
     '                 CONVERTIMOS A PDF EL TIF Y COPIAMOS A RUTA DE DESTINO
          Camino = ""
          Dim NumPagx As Double
          
          'Camino = ""
          NumPagx = IDOC.PaginasUD("VOL_SINIESTROS", RsCab.Fields("IDFACTURA").value)
          For I = 1 To NumPagx
             Camino = Camino & " " & Chr(34) & IDOC.ImagenObjeto("VOL_SINIESTROS", RsCab.Fields("IDFACTURA"), I) & Chr(34)

          Next I
'
'
'          '___________________________________________________________________________________________________________
'                                                                    'NUEVO CODIGO  GUARDAR PDF
'          '___________________________________________________________________________________________________________
'                Dim Result As Integer
'                Dim Longitud As Integer
'                Dim nombrenuevo As String
'          NumPagx = IDOC.PaginasUD("VOL_SINIESTROS", RsCab.Fields("IDFACTURA").value)
'          For i = 1 To NumPagx
'                Camino = IDOC.ImagenObjeto("VOL_SINIESTROS", RsCab.Fields("IDFACTURA"), i)
'                'Longitud = Len(Camino)
'                'nombrenuevo = Mid(Camino, 1, Longitud - 4)
'                nombrenuevo = Camino & ".tif"
'
'                Name Camino As nombrenuevo
'
'                Result = I2PDF_AddImage(nombrenuevo)
'                If (Result > 0) Then
'                    MessageBox 0, "I2PDF_AddImage returned error code " + CStr(Result), "Error", 0
'                    Exit Sub
'                End If
'
'          Next i
'                Dim pp As String
'                pp = Ruta & Replace(RsCab.Fields("NUM_AUTORIZACION"), "/", "-") & "_" & i - 1 & ".pdf"
'                Result = I2PDF_MakePDF(Ruta & Replace(RsCab.Fields("NUM_AUTORIZACION"), "/", "-") & "_" & i - 1 & ".pdf", OPTION_NONE, VarPtr(errorDLL(0)), UBound(errorDLL))
'                If (Result > 0) Then
'                    errorText = StrConv(errorDLL, vbUnicode)
'                    If (Result = 3) Then
'                        MessageBox 0, "I2PDF_MakePDF returned error " + errorText, "Error", 0
'                    Else
'                        MessageBox 0, "I2PDF_MakePDF returned error code " + CStr(Result), "Error", 0
'                    End If
'                    Exit Sub
'                End If
'          For i = 1 To NumPagx
'                Camino = IDOC.ImagenObjeto("VOL_SINIESTROS", RsCab.Fields("IDFACTURA"), i)
'                'Longitud = Len(Camino)
'                'nombrenuevo = Mid(Camino, 1, Longitud - 5)
'                nombrenuevo = Camino & ".tif"
'                Name nombrenuevo As Camino
'          Next i
'
'          '___________________________________________________________________________________________________________
'                                                                    'FIN NUEVO CODIGO  GUARDAR PDF
'          '___________________________________________________________________________________________________________


          '___________________________________________________________________________________________________________
                                                                    'CODIGO ORIGINAL GUARDAR PDF
          '___________________________________________________________________________________________________________
          Visualizador.ImageFileName = Camino
          Visualizador.SaveFileName = Ruta & Replace(RsCab.Fields("NUM_AUTORIZACION"), "/", "-") & "_" & NumFacturas & ".pdf"
          'Visualizador.SaveFileName = Ruta & RsCab.Fields("NIF") & "_" & Replace(RsCab.Fields("NUM_FACTURA"), "/", "-") & "_" & NumFacturas & ".pdf" ' Set name for file"
          Visualizador.SaveFlag = 0                    ' Set to insert into existing file
          Visualizador.SaveMultipage = 1               ' Set to multipage file
          Visualizador.SaveOrientation = 1             ' Save the file in landscape
          Visualizador.SavePackaging = &H100000        ' Save as PDF file
          Visualizador.SaveRangeMode = 0
          If NumPagx > 0 Then
            On Error Resume Next
            Visualizador.SavePages
                If Err.Number = 5524 Then
                            On Error Resume Next
                            NumPagx = IDOC.PaginasUD("VOL_SINIESTROS", RsCab.Fields("IDFACTURA").value)
                            If Err.Number = 91 Then Exit Sub
                            Dim Fiche As String
                            Dim Tif As String
                            Dim IdObj As Double
                            Dim Rs As New ADODB.Recordset
                            Dim Rs2 As New ADODB.Recordset
                            Camino = ""
                            For I = 1 To NumPagx
                               Camino = Camino & Chr(10) & IDOC.ImagenObjeto("VOL_SINIESTROS", RsCab.Fields("IDFACTURA"), I)
                               Tif = right(Camino, 12)
                               Fiche = Fiche & " " & Tif
                               Tif = left(Tif, 8)
                            Next I
                            Rs.Open "select * from e_obje00 where idficha=" & RsCab.Fields("IDFACTURA") & " and idficher='" & Tif & "' order by idobj", Cn, 3, 1
                                 Do While Not Rs.EOF
                                     IdObj = Rs!IdObj
                                     Rs2.Open "select * from tif where idobj=" & IdObj & " and idfactura=" & RsCab.Fields("IDFACTURA"), Cn, 3, 1
                                        Camino = Camino & Chr(10) & Rs2!RutaOrigen & Rs2!NOMBREFICHERO
                                     Rs2.Close
                                     Rs.MoveNext
                                 Loop
                            Rs.Close
                            MsgBox "Alguno de los siguientes ficheros no se encuentra en el directorio " & Camino

                            Exit Sub
                End If


          End If
'          ___________________________________________________________________________________________________________
'                                                                    FIN CODIGO ORIGINAL GUARDAR PDF
'          ___________________________________________________________________________________________________________


          Visualizador.ImageFileName = ""
     '**************************************************************************************************
     NumFacturas = NumFacturas + 1
     LblNum.Caption = NumFacturas
     LblNum.Refresh
     PB.value = NumFacturas
     PB.Refresh
     ImpTotal = ImpTotal + RsCab.Fields("TOTAL")
     MaximoId = RsCab.Fields("IDFACTURA")
     If Tope <> 0 Then
        'Si hay numero de Facturas fijado comprobamos si hemos llegado al mismo
        If Tope = NumFacturas Then GoTo Finalizar
     End If
    RsCab.MoveNext
   Wend

Finalizar:
   'Introducimos Fin de Fichero
   NumLineas = NumLineas + 1
   Print #Fich, "90" & FormatNumCierre(NumLineas, 15) & FormatNumCierre(NumFacturas, 15) & FormatNum(ImpTotal, 20)
  RsCab.Close
  If ReExportacion = False Then
    'Registramos la exportación en la BD
    IdExpor = ObjHerramientas.FunAutoNumerico("EXPORTACIONES_SINIESTRO")
    While IdExpor = -1
        IdExpor = ObjHerramientas.FunAutoNumerico("EXPORTACIONES_SINIESTRO")
    Wend
    Sql = "INSERT INTO EXPORTACIONES_SINIESTRO (IDEXPORTACION,MINIMO_ID,MAXIMO_ID,TOTAL_FACTURAS,NOMBRE_FICHERO,FECHA,COMENTARIO,CLAVE) " & _
            "VALUES (" & IdExpor & "," & MinimoId & "," & MaximoId & "," & NumFacturas & ",'" & Ruta & Trim(TxtNombre) & ".txt" & "','" & _
            Date & "','" & TxtComentario & "','" & txtClaveFichero & "')"
    Cn.Execute Sql
  End If
  '********* Exportamos las facturas rechazadas ***************************
  ExportarRechazadasSiniestro MinimoId, MaximoId, Ruta
  '************************************************************************
  Set RsCab = Nothing
  Set RsDet = Nothing
  Close Fich
    
    Entrega = TxtComentario
    Tipo = "Siniestros"
    Lon = InStr(Entrega, "_")
    LonTotal = Len(Entrega)
    Entrega = right(Entrega, (LonTotal - Lon))
    If InStr(Entrega, "_") Then
        Lon = InStr(Entrega, "_")
        LonTotal = Len(Entrega)
        Entrega = left(Entrega, Lon - 1)
    End If
    Clave = txtClaveFichero
    FechaEnvio = TxtFechaEnvio.text
    Rs.Open "SELECT MAX(FECHA_INDEXACION) AS FECHA_REALIZACION FROM FACTURAS_SINIESTRO WHERE CLAVE='" & Clave & "'", Cn, 3, 1
        FechaRealizacion = Rs!FECHA_REALIZACION
    Rs.Close
    
    Rs.Open "SELECT COUNT(*) AS TOTFAC FROM FACTURAS_SINIESTRO WHERE CLAVE='" & Clave & "' AND RECHAZADA='N'", Cn, 3, 1
        TotFac = Rs!TotFac
    Rs.Close
      
    Rs.Open "SELECT COUNT(*) AS FacRev FROM E_OBJE00 INNER JOIN FACTURAS_SINIESTRO ON E_OBJE00.IDFICHA = FACTURAS_SINIESTRO.IDFACTURA" & _
                 " WHERE     (FACTURAS_SINIESTRO.CLAVE = '" & Clave & "') and e_obje00.idtbl=2", Cn, 3, 1
      FacRev = Rs!FacRev
    Rs.Close
      
    
    Rs.Open "SELECT COUNT(*) AS IMAFacRech FROM E_OBJE00 INNER JOIN FACTURAS_SINIESTRO ON E_OBJE00.IDFICHA = FACTURAS_SINIESTRO.IDFACTURA" & _
                 " WHERE     (FACTURAS_SINIESTRO.CLAVE = '" & Clave & "') AND RECHAZADA='S' and e_obje00.idtbl=2", Cn, 3, 1
        ImaFacRech = Rs!ImaFacRech
    Rs.Close

    Rs.Open "SELECT COUNT(*) AS FacRech FROM  FACTURAS_SINIESTRO" & _
                 " WHERE     (FACTURAS_SINIESTRO.CLAVE = '" & Clave & "') AND RECHAZADA='S'", Cn, 3, 1
        FacRech = Rs!FacRech
    Rs.Close

  FacInc = TxtFacInc
  
  Rs.Open "SELECT idobj  FROM E_OBJE00 INNER JOIN FACTURAS_SINIESTRO ON E_OBJE00.IDFICHA = FACTURAS_SINIESTRO.IDFACTURA" & _
             " WHERE     (FACTURAS_SINIESTRO.CLAVE = '" & Clave & "') and e_obje00.idtbl=2", Cn, 3, 1
    IdFicher = Rs!IdObj
  Rs.Close
  
  Rs.Open "select * from tif where idobj=" & IdFicher
    RutaFich = Rs!RutaOrigen
  Rs.Close

  RutaFich = Mid(RutaFich, 1, Len(RutaFich) - 1)
'  p = InStrRev(RutaFich, "\") + 1
'  RutaFich = Mid(RutaFich, 1, p - 1)
     
  
  Rs.Open "select count(*) as FacIndexadas from tif where rutaorigen LIKE'" & RutaFich & "%'", Cn, 3, 1
    FacIndexadas = Rs!FacIndexadas
  Rs.Close
  
  Rs.Open "select count(*) as factras from tif where rutaorigen LIKE'" & RutaFich & "%' and estado='I'", Cn, 3, 1
    FacTras = Rs!FacTras - 1
    FacTras = FacTras - FacInc
  Rs.Close
  
  GenerarExcel
  
    Cn.Execute "update facturas_siniestro set exportado='S' where clave='" & Clave & "'"
    Cn.Execute "update facturas_siniestro set FECHA_ENVIO='" & TxtFechaEnvio.text & "' where clave='" & Clave & "'"
    Cn.Execute "update facturas_siniestro set FacInc='" & TxtFacInc.text & "' where clave='" & Clave & "'"
  
  MsgBox "La Exportación ha sido realizada con éxito", vbInformation, "Exportación Terminada"
  CmdSalir.Enabled = True
End Sub

Private Sub ExportarRechazadasSiniestro(MinimoId As Double, MaximoId As Double, Ruta As String)
'Exportamos las Rechazadas que están comprendidas entre los Id pasados como parámetro
Dim Sql                     As String
Dim RsRechazadas            As ADODB.Recordset
Dim RutaRechazadas          As String
Dim Camino                  As String
Dim NumFacturas             As Long
Dim I                       As Integer
Dim Fich                    As Integer

    Sql = "SELECT * FROM FACTURAS_SINIESTRO WHERE RECHAZADA='S' AND CLAVE='" & txtClaveFichero & "'"
'    Sql = "SELECT * FROM FACTURAS_SINIESTRO WHERE IDFACTURA>=" & MinimoId & " AND IDFACTURA<=" & MaximoId & _
'          " AND RECHAZADA='S' AND CLAVE='" & txtClaveFichero & "'"
    Set RsRechazadas = New ADODB.Recordset
    RsRechazadas.Open Sql, Cn, adOpenStatic, adLockReadOnly
    If RsRechazadas.EOF Then Exit Sub
    On Error GoTo existedir
    MkDir Ruta & "Rechazadas"
    On Error GoTo 0
    RutaRechazadas = Ruta & "Rechazadas\"
    NumFacturas = 0
    While Not RsRechazadas.EOF
    
    '**************************************************************************************************
    '                 CONVERTIMOS A PDF EL TIF Y COPIAMOS A RUTA DE DESTINO
          Camino = ""
          For I = 1 To IDOC.PaginasUD("VOL_SINIESTROS", RsRechazadas.Fields("IDFACTURA").value)
          'For i = 1 To IDOC.PaginasUD("VOL_RECHA_SIN", RsRechazadas.Fields("IDFACTURA").Value)
             Camino = Camino & " " & Chr(34) & IDOC.ImagenObjeto("VOL_SINIESTROS", RsRechazadas.Fields("IDFACTURA"), I) & Chr(34)
             'Camino = Camino & " " & Chr(34) & IDOC.ImagenObjeto("VOL_RECHA_SIN", RsRechazadas.Fields("IDFACTURA"), i) & Chr(34)
          Next I
          Visualizador.ImageFileName = Camino
          Visualizador.SaveFileName = RutaRechazadas & Replace(RsRechazadas.Fields("NUM_AUTORIZACION"), "/", "-") & "_R" & NumFacturas & ".pdf"
          'Visualizador.SaveFileName = Ruta & RsCab.Fields("NIF") & "_" & Replace(RsCab.Fields("NUM_FACTURA"), "/", "-") & "_" & NumFacturas & ".pdf" ' Set name for file"
          Visualizador.SaveFlag = 0                    ' Set to insert into existing file
          Visualizador.SaveMultipage = 1               ' Set to multipage file
          Visualizador.SaveOrientation = 1             ' Save the file in landscape
          Visualizador.SavePackaging = &H100000        ' Save as PDF file
          Visualizador.SaveRangeMode = 0
          On Error Resume Next
          Visualizador.SavePages
          On Error GoTo 0
          Visualizador.ImageFileName = ""
     '*************************************************************************************************
        NumFacturas = NumFacturas + 1
        RsRechazadas.MoveNext
    Wend
    Close Fich
    RsRechazadas.Close
    Sql = "SELECT FACS.NUM_AUTORIZACION,FACS.NUM_FACTURA,FACS.IVA,FACS.BASE,FACS.DTO,FACS.IMPORTE_IVA," & _
          "FACS.TOTAL,FACS.NIF,FACS.FECHARECEPCION,FACS.MATRICULA,MOT.DESCRIPCION FROM FACTURAS_SINIESTRO AS FACS,MOTIVOS AS MOT," & _
          "FACTURAS_RECHAZADAS AS FACSRECS WHERE FACS.RECHAZADA='S' " & _
          "AND MOT.IDMOTIVO=FACSRECS.IDMOTIVO AND FACS.IDFACTURA=FACSRECS.IDFACTURA " & _
          "AND FACS.IDFACTURA>=" & MinimoId & " AND FACS.IDFACTURA<=" & MaximoId & " AND FACS.CLAVE='" & txtClaveFichero & "'"
    RsRechazadas.Open Sql, Cn, adOpenStatic, adLockReadOnly
    Fich = FreeFile
    Open RutaRechazadas & "Rechazadas.txt" For Output As #Fich
    Print #Fich, FormatCad("AUTORIZACION", 15) & " " & _
                     FormatCad("NUM_FACTURA", 15) & " " & _
                     FormatCad("%IVA", 10) & " " & _
                     FormatCad("BASE", 10) & " " & _
                     FormatCad("DTO", 12) & " " & _
                     FormatCad("IMPORTE_IVA", 12) & " " & _
                     FormatCad("TOTAL", 12) & " " & _
                     FormatCad("NIF", 12) & " " & _
                     FormatCad(Replace("FECHARECEPCION", "/", ""), 20) & _
                     FormatCad("MATRICULA", 12) & _
                     "MOTIVO" & " "
   
    While Not RsRechazadas.EOF
        Dim Mat As String
    If IsNull(RsRechazadas.Fields(9)) Then
        Mat = ""
    Else
        Mat = RsRechazadas.Fields(9)
    End If
        Print #Fich, FormatCad(RsRechazadas.Fields(0), 15) & " " & _
                     FormatCad(RsRechazadas.Fields(1), 15) & " " & _
                     FormatCad(RsRechazadas.Fields(2), 10) & " " & _
                     FormatCad(RsRechazadas.Fields(3), 10) & " " & _
                     FormatCad(RsRechazadas.Fields(4), 12) & " " & _
                     FormatCad(RsRechazadas.Fields(5), 12) & " " & _
                     FormatCad(RsRechazadas.Fields(6), 12) & " " & _
                     FormatCad(RsRechazadas.Fields(7), 12) & " " & _
                     FormatCad(Replace(RsRechazadas.Fields(8), "/", ""), 20) & " " & _
                     FormatCad(Mat, 12) & " " & _
                     RsRechazadas.Fields(10) & " "

        RsRechazadas.MoveNext
    Wend
    Close Fich
     RsRechazadas.Close
     Set RsRechazadas = Nothing
    Exit Sub
existedir:
    If MsgBox("Ya existe el directorio para rechazadas en " & Ruta & Chr(13) & "¿Desea generar las rechazadas en este directorio?" & Chr(13) & "Nota: si selecciona NO no se generararn las rechazadas", vbYesNo + vbCritical, "Directorio existente") = vbNo Then
        Exit Sub
    Else
        Resume Next
    End If
End Sub

Private Sub ExportarRechazadasMantenimiento(MinimoId As Double, MaximoId As Double, Ruta As String)
'Exportamos las Rechazadas que están comprendidas entre los Id pasados como parámetro
Dim Sql                     As String
Dim RsRechazadas            As ADODB.Recordset
Dim RutaRechazadas          As String
Dim Camino                  As String
Dim NumFacturas             As Long
Dim I                       As Integer
Dim Fich                    As Integer
Dim Rs As New ADODB.Recordset

    Sql = "SELECT * FROM FACTURAS_MANTENIMIENTO WHERE RECHAZADA='S' AND CLAVE='" & txtClaveFichero & "'"
'    Sql = "SELECT * FROM FACTURAS_SINIESTRO WHERE IDFACTURA>=" & MinimoId & " AND IDFACTURA<=" & MaximoId & _
'          " AND RECHAZADA='S' AND CLAVE='" & txtClaveFichero & "'"
    Set RsRechazadas = New ADODB.Recordset
    RsRechazadas.Open Sql, Cn, adOpenStatic, adLockReadOnly
    If RsRechazadas.EOF Then Exit Sub
    On Error GoTo existedir
    MkDir Ruta & "Rechazadas"
    On Error GoTo 0
    RutaRechazadas = Ruta & "Rechazadas\"
    NumFacturas = 0
    Rs.Open " select min(idfactura) from FACTURAS_MANTENIMIENTO WHERE RECHAZADA='S' AND CLAVE='" & txtClaveFichero & "'", Cn, 3, 1
        MinimoId = Rs(0)
    Rs.Close
    Rs.Open " select max(idfactura) from FACTURAS_MANTENIMIENTO WHERE RECHAZADA='S' AND CLAVE='" & txtClaveFichero & "'", Cn, 3, 1
        MaximoId = Rs(0)
    Rs.Close
    
    While Not RsRechazadas.EOF
    
    '**************************************************************************************************
    '                 CONVERTIMOS A PDF EL TIF Y COPIAMOS A RUTA DE DESTINO
          Camino = ""
          For I = 1 To IDOC.PaginasUD("VOL_MANTENIMIENTOS", RsRechazadas.Fields("IDFACTURA").value)
          'For i = 1 To IDOC.PaginasUD("VOL_RECHA_MANT", RsRechazadas.Fields("IDFACTURA").Value)
             Camino = Camino & " " & Chr(34) & IDOC.ImagenObjeto("VOL_MANTENIMIENTOS", RsRechazadas.Fields("IDFACTURA"), I) & Chr(34)
             'Camino = Camino & " " & Chr(34) & IDOC.ImagenObjeto("VOL_RECHA_MANT", RsRechazadas.Fields("IDFACTURA"), i) & Chr(34)
          Next I
          Visualizador.ImageFileName = Camino
          Visualizador.SaveFileName = RutaRechazadas & Replace(RsRechazadas.Fields("NUM_AUTORIZACION"), "/", "-") & "_R" & NumFacturas & ".pdf"
          'Visualizador.SaveFileName = Ruta & RsCab.Fields("NIF") & "_" & Replace(RsCab.Fields("NUM_FACTURA"), "/", "-") & "_" & NumFacturas & ".pdf" ' Set name for file"
          Visualizador.SaveFlag = 0                    ' Set to insert into existing file
          Visualizador.SaveMultipage = 1               ' Set to multipage file
          Visualizador.SaveOrientation = 1             ' Save the file in landscape
          Visualizador.SavePackaging = &H100000        ' Save as PDF file
          Visualizador.SaveRangeMode = 0
          On Error Resume Next
          Visualizador.SavePages
          On Error GoTo 0
          Visualizador.ImageFileName = ""
     '*************************************************************************************************
        NumFacturas = NumFacturas + 1
        RsRechazadas.MoveNext
    Wend
    Close Fich
    RsRechazadas.Close
    On Error GoTo 0
    Sql = "SELECT FACS.NUM_AUTORIZACION,FACS.NUM_FACTURA,FACS.IVA,FACS.BASE,FACS.DTO,FACS.IMPORTE_IVA," & _
          "FACS.TOTAL,FACS.NIF,FACS.FECHARECEPCION,FACS.MATRICULA,MOT.DESCRIPCION FROM FACTURAS_MANTENIMIENTO AS FACS,MOTIVOS AS MOT," & _
          "FACTURAS_RECHAZADAS AS FACSRECS WHERE FACS.RECHAZADA='S' " & _
          "AND MOT.IDMOTIVO=FACSRECS.IDMOTIVO AND FACS.IDFACTURA=FACSRECS.IDFACTURA " & _
          "AND FACS.IDFACTURA>=" & MinimoId & " AND FACS.IDFACTURA<=" & MaximoId & " AND FACS.CLAVE='" & txtClaveFichero & "'"
    RsRechazadas.Open Sql, Cn, adOpenStatic, adLockReadOnly
    Fich = FreeFile
    Open RutaRechazadas & "Rechazadas.txt" For Output As #Fich
    Print #Fich, FormatCad("AUTORIZACION", 15) & " " & _
                     FormatCad("NUM_FACTURA", 15) & " " & _
                     FormatCad("%IVA", 10) & " " & _
                     FormatCad("BASE", 10) & " " & _
                     FormatCad("DTO", 12) & " " & _
                     FormatCad("IMPORTE_IVA", 12) & " " & _
                     FormatCad("TOTAL", 12) & " " & _
                     FormatCad("NIF", 12) & " " & _
                     FormatCad(Replace("FECHARECEPCION", "/", ""), 20) & _
                     FormatCad("MATRICULA", 12) & _
                     "MOTIVO" & " "
   Dim Mat As String
   Dim FechRecp As String
    
    While Not RsRechazadas.EOF
        If IsNull(RsRechazadas.Fields(9)) Then
            Mat = ""
        Else
            Mat = RsRechazadas.Fields(9)
        End If
        If IsNull(RsRechazadas.Fields(8)) Then
            FechRecp = ""
        Else
            FechRecp = RsRechazadas.Fields(8)
        End If
        
        Print #Fich, FormatCad(RsRechazadas.Fields(0), 15) & " " & _
                     FormatCad(RsRechazadas.Fields(1), 15) & " " & _
                     FormatCad(RsRechazadas.Fields(2), 10) & " " & _
                     FormatCad(RsRechazadas.Fields(3), 10) & " " & _
                     FormatCad(RsRechazadas.Fields(4), 12) & " " & _
                     FormatCad(RsRechazadas.Fields(5), 12) & " " & _
                     FormatCad(RsRechazadas.Fields(6), 12) & " " & _
                     FormatCad(RsRechazadas.Fields(7), 12) & " " & _
                     FormatCad(Replace(FechRecp, "/", ""), 20) & " " & _
                     FormatCad(Mat, 12) & " " & _
                     RsRechazadas.Fields(10) & " "

        RsRechazadas.MoveNext
    Wend
    Close Fich
     RsRechazadas.Close
     Set RsRechazadas = Nothing
    Exit Sub
existedir:
    If MsgBox("Ya existe el directorio para rechazadas en " & Ruta & Chr(13) & "¿Desea generar las rechazadas en este directorio?" & Chr(13) & "Nota: si selecciona NO no se generararn las rechazadas", vbYesNo + vbCritical, "Directorio existente") = vbNo Then
        Exit Sub
    Else
        Resume Next
    End If
End Sub

Private Function FormatNumCierre(Valor As Double, NumCar As Integer) As String
'*** Formateamos los números de cierre de la factura: nº lineas y nº facturas que no se multiplican por 100 ***
 Dim ValorCad           As String
 Dim CadBlancos         As String
 Dim I                  As Integer

    ValorCad = CStr(Valor)
    CadBlancos = ""
    For I = Len(ValorCad) + 1 To NumCar
        CadBlancos = CadBlancos & " "
    Next I
    FormatNumCierre = ValorCad & CadBlancos
End Function

Private Function FormatNum(Valor As Double, NumCar As Integer) As String
'*** Formateo de los números según formato pedido para el Fichero ***
 Dim ValorCad           As String
 Dim CadBlancos         As String
 Dim I                  As Integer
 
    If Valor = 0 Then
        ValorCad = "0000"
    Else
        Valor = (Valor * 100)
        ValorCad = CStr(Valor)
        If Len(ValorCad) = 3 Then ValorCad = "0" & ValorCad
        If Len(ValorCad) = 2 Then ValorCad = "00" & ValorCad
    End If
    FormatNum = left(ValorCad & String(NumCar, " "), NumCar)
'    CadBlancos = ""
'    For i = Len(ValorCad) + 1 To NumCar
'        CadBlancos = CadBlancos & " "
'    Next i
'    FormatNum = ValorCad & CadBlancos
End Function

Private Function FormatCad(Valor As String, NumCar As Integer) As String
'*** Formateo de las cadenas según formato pedido para el Fichero ***
 Dim CadBlancos         As String
 Dim I                  As Integer
    
    If Valor = "" Then Valor = "-"
    CadBlancos = Valor & String(NumCar, " ")
    'CadBlancos = ""
    'For i = Len(Valor) + 1 To NumCar
    '    CadBlancos = CadBlancos & " "
    'Next i
    FormatCad = left(CadBlancos, NumCar)
End Function


Private Sub TxtConFecDes_LostFocus()
    CmdBuscar_Click
End Sub

Private Sub TxtConFecHas_LostFocus()
    CmdBuscar_Click
End Sub

Private Sub TxtConNom_KeyUp(KeyCode As Integer, Shift As Integer)
    CmdBuscar_Click
End Sub

Private Sub TxtConTot_KeyUp(KeyCode As Integer, Shift As Integer)
    CmdBuscar_Click
End Sub

Private Sub TxtNombre_LostFocus()
    TxtRuta = Dir1.Path
    If right(TxtRuta, 1) <> "\" Then TxtRuta = TxtRuta & "\"
    TxtRuta = TxtRuta & TxtNombre & ".txt"
    txtClaveFichero.text = TxtNombre.text
End Sub

Private Sub TxtNumero_KeyPress(KeyAscii As Integer)
    ObjHerramientas.SubDepuraNumeros KeyAscii, TxtNumero, 6
End Sub
