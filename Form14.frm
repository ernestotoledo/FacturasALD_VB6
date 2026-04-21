VERSION 5.00
Object = "{49CBFCC0-1337-11D2-9BBF-00A024695830}#1.0#0"; "tinumb8.ocx"
Object = "{E2D000D0-2DA1-11D2-B358-00104B59D73D}#1.0#0"; "titext8.ocx"
Object = "{0AFE7BE0-11B7-4A3E-978D-D4501E9A57FE}#1.0#0"; "c1sizer.ocx"
Object = "{A49CE0E0-C0F9-11D2-B0EA-00A024695830}#1.0#0"; "tidate8.ocx"
Object = "{562E3E04-2C31-4ECE-83F4-4017EEE51D40}#8.0#0"; "todg8.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{FD1D2C84-4E8F-44D5-B4CB-18C9D294828C}#1.15#0"; "AxIDOC.ocx"
Object = "{C290C003-1BC6-46B7-8CA0-341CBA78B6EA}#1.1#0"; "AxView.ocx"
Begin VB.Form FrmFacturas 
   Caption         =   "Carga de Facturas ALD"
   ClientHeight    =   10860
   ClientLeft      =   75
   ClientTop       =   345
   ClientWidth     =   15240
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "Form14.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   10860
   ScaleWidth      =   15240
   Begin AxIDOC.scnIDOC IDOC 
      Height          =   135
      Left            =   0
      TabIndex        =   128
      Top             =   480
      Visible         =   0   'False
      Width           =   375
      _ExtentX        =   661
      _ExtentY        =   238
   End
   Begin VB.CommandButton CmdAyuda 
      Height          =   400
      Index           =   1
      Left            =   2850
      Picture         =   "Form14.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   98
      ToolTipText     =   "Ayuda"
      Top             =   90
      Width           =   400
   End
   Begin VB.Frame Frame1 
      Height          =   495
      Left            =   720
      TabIndex        =   96
      Top             =   0
      Width           =   1965
      Begin VB.CheckBox ChkZoom 
         Caption         =   "Zoom Automático"
         Height          =   225
         Left            =   180
         TabIndex        =   97
         Top             =   180
         Value           =   1  'Checked
         Width           =   1605
      End
   End
   Begin VB.CommandButton CmdVols 
      Caption         =   "Volumenes"
      Height          =   405
      Left            =   2220
      TabIndex        =   81
      Top             =   30
      Visible         =   0   'False
      Width           =   945
   End
   Begin VB.CommandButton CmdMas 
      Height          =   400
      Left            =   450
      Style           =   1  'Graphical
      TabIndex        =   79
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
      TabIndex        =   56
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
      TabIndex        =   55
      ToolTipText     =   "Ayuda"
      Top             =   120
      Visible         =   0   'False
      Width           =   400
   End
   Begin VB.CommandButton CmdSalir 
      Height          =   400
      Left            =   4230
      Style           =   1  'Graphical
      TabIndex        =   54
      ToolTipText     =   "Salir de la aplicación"
      Top             =   90
      Width           =   400
   End
   Begin VB.CommandButton CmdOrigen 
      Height          =   400
      Left            =   3750
      Style           =   1  'Graphical
      TabIndex        =   53
      ToolTipText     =   "Abrir Carpeta de Facturas"
      Top             =   90
      Width           =   400
   End
   Begin VB.CommandButton CmdExportar 
      Height          =   400
      Left            =   3300
      Style           =   1  'Graphical
      TabIndex        =   52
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
         NumListImages   =   12
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Form14.frx":0454
            Key             =   "Aceptar"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Form14.frx":05AE
            Key             =   "Prohibido"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Form14.frx":0B48
            Key             =   "Apartar"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Form14.frx":0CA2
            Key             =   "Ayuda"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Form14.frx":0DFC
            Key             =   "Salir"
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Form14.frx":0F56
            Key             =   "Carpeta"
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Form14.frx":10B0
            Key             =   "Exportar"
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Form14.frx":164A
            Key             =   "Maestro"
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Form14.frx":17A4
            Key             =   "Modificar"
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Form14.frx":18FE
            Key             =   "Cancelar"
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Form14.frx":1E98
            Key             =   "Baja"
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Form14.frx":1FF2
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
            Picture         =   "Form14.frx":214C
            Key             =   "Salir"
         EndProperty
      EndProperty
   End
   Begin C1SizerLibCtl.C1Elastic Fondo 
      Height          =   10695
      Left            =   4740
      TabIndex        =   45
      TabStop         =   0   'False
      Top             =   60
      Width           =   10485
      _cx             =   18494
      _cy             =   18865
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
      _GridInfo       =   $"Form14.frx":2466
      AccessibleName  =   ""
      AccessibleDescription=   ""
      AccessibleValue =   ""
      AccessibleRole  =   9
      Begin AxView.scnAxView AxView 
         Height          =   10515
         Left            =   3945
         TabIndex        =   130
         Top             =   90
         Width           =   6450
         _ExtentX        =   11377
         _ExtentY        =   18547
      End
      Begin C1SizerLibCtl.C1Elastic C1Elastic3 
         Height          =   10515
         Left            =   90
         TabIndex        =   47
         TabStop         =   0   'False
         Top             =   90
         Width           =   3795
         _cx             =   6694
         _cy             =   18547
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
         FrameStyle      =   0
         FrameWidth      =   1
         FrameColor      =   -2147483628
         FrameShadow     =   -2147483632
         FloodStyle      =   1
         _GridInfo       =   $"Form14.frx":24AB
         AccessibleName  =   ""
         AccessibleDescription=   ""
         AccessibleValue =   ""
         AccessibleRole  =   9
         Begin VB.Frame Frame3 
            BorderStyle     =   0  'None
            Caption         =   "Frame3"
            Height          =   6105
            Left            =   90
            TabIndex        =   131
            Top             =   4320
            Width           =   3615
            Begin TrueOleDBGrid80.TDBGrid GrdFicheros 
               Bindings        =   "Form14.frx":24FA
               Height          =   6105
               Left            =   0
               TabIndex        =   132
               Top             =   0
               Width           =   3615
               _ExtentX        =   6376
               _ExtentY        =   10769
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
               Columns(1).DataField=   "NOMBRE"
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
            Height          =   5940
            Left            =   90
            TabIndex        =   50
            Top             =   4320
            Width           =   3615
         End
         Begin VB.DirListBox Dir1 
            Height          =   3690
            Left            =   90
            TabIndex        =   49
            Top             =   495
            Width           =   3615
         End
         Begin VB.DriveListBox Drive1 
            Height          =   315
            Left            =   90
            TabIndex        =   48
            Top             =   90
            Width           =   3615
         End
      End
   End
   Begin TabDlg.SSTab TabFacturas 
      Height          =   10155
      Left            =   30
      TabIndex        =   57
      Top             =   600
      Width           =   4695
      _ExtentX        =   8281
      _ExtentY        =   17912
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
      TabPicture(0)   =   "Form14.frx":2514
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "CmdManApartar"
      Tab(0).Control(1)=   "CmdManAceptar"
      Tab(0).Control(2)=   "CmdManAlta"
      Tab(0).Control(3)=   "FraDetMantenimiento"
      Tab(0).Control(4)=   "FraCabMantenimiento"
      Tab(0).Control(5)=   "CmdManBaja"
      Tab(0).Control(6)=   "CmdManModificar"
      Tab(0).Control(7)=   "CmdManCancelar"
      Tab(0).Control(8)=   "CmdDetAlta"
      Tab(0).Control(9)=   "CmdDetAceptar"
      Tab(0).Control(10)=   "CmdDetBaja"
      Tab(0).Control(11)=   "CmdDetModificacion"
      Tab(0).Control(12)=   "CmdDetCancelar"
      Tab(0).ControlCount=   13
      TabCaption(1)   =   "   Fac Siniestro   "
      TabPicture(1)   =   "Form14.frx":2530
      Tab(1).ControlEnabled=   -1  'True
      Tab(1).Control(0)=   "CmdSinAlta"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).Control(1)=   "FraCabSin"
      Tab(1).Control(1).Enabled=   0   'False
      Tab(1).Control(2)=   "CmdSinBaja"
      Tab(1).Control(2).Enabled=   0   'False
      Tab(1).Control(3)=   "CmdSinModificar"
      Tab(1).Control(3).Enabled=   0   'False
      Tab(1).Control(4)=   "CmdSinApartar"
      Tab(1).Control(4).Enabled=   0   'False
      Tab(1).Control(5)=   "CmdDetSinAceptar"
      Tab(1).Control(5).Enabled=   0   'False
      Tab(1).Control(6)=   "CmdDetSinAlta"
      Tab(1).Control(6).Enabled=   0   'False
      Tab(1).Control(7)=   "CmdDetSinBaja"
      Tab(1).Control(7).Enabled=   0   'False
      Tab(1).Control(8)=   "CmdDetSinModificar"
      Tab(1).Control(8).Enabled=   0   'False
      Tab(1).Control(9)=   "CmdDetSinCancelar"
      Tab(1).Control(9).Enabled=   0   'False
      Tab(1).Control(10)=   "CmdSinAceptar"
      Tab(1).Control(10).Enabled=   0   'False
      Tab(1).Control(11)=   "CmdSinCancelar"
      Tab(1).Control(11).Enabled=   0   'False
      Tab(1).Control(12)=   "FraDetSin"
      Tab(1).Control(12).Enabled=   0   'False
      Tab(1).Control(13)=   "AdoFicheros"
      Tab(1).Control(13).Enabled=   0   'False
      Tab(1).Control(14)=   "GrdSiniestro"
      Tab(1).Control(14).Enabled=   0   'False
      Tab(1).ControlCount=   15
      TabCaption(2)   =   " Consultas "
      TabPicture(2)   =   "Form14.frx":254C
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "GrdConsultas"
      Tab(2).Control(1)=   "AdoConsultas"
      Tab(2).Control(2)=   "Frame2"
      Tab(2).ControlCount=   3
      Begin TrueOleDBGrid80.TDBGrid GrdSiniestro 
         Bindings        =   "Form14.frx":2568
         Height          =   2595
         Left            =   120
         TabIndex        =   129
         Top             =   7410
         Width           =   4425
         _ExtentX        =   7805
         _ExtentY        =   4577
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
         _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bgcolor=&H80000018&"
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
         _StyleDefs(34)  =   "Splits(0).Columns(1).Style:id=32,.parent=13,.bgcolor=&HBFECFF&"
         _StyleDefs(35)  =   "Splits(0).Columns(1).HeadingStyle:id=29,.parent=14"
         _StyleDefs(36)  =   "Splits(0).Columns(1).FooterStyle:id=30,.parent=15"
         _StyleDefs(37)  =   "Splits(0).Columns(1).EditorStyle:id=31,.parent=17"
         _StyleDefs(38)  =   "Splits(0).Columns(2).Style:id=46,.parent=13,.bgcolor=&HBFECFF&"
         _StyleDefs(39)  =   "Splits(0).Columns(2).HeadingStyle:id=43,.parent=14"
         _StyleDefs(40)  =   "Splits(0).Columns(2).FooterStyle:id=44,.parent=15"
         _StyleDefs(41)  =   "Splits(0).Columns(2).EditorStyle:id=45,.parent=17"
         _StyleDefs(42)  =   "Splits(0).Columns(3).Style:id=50,.parent=13,.bgcolor=&HFFF1D9&"
         _StyleDefs(43)  =   "Splits(0).Columns(3).HeadingStyle:id=47,.parent=14"
         _StyleDefs(44)  =   "Splits(0).Columns(3).FooterStyle:id=48,.parent=15"
         _StyleDefs(45)  =   "Splits(0).Columns(3).EditorStyle:id=49,.parent=17"
         _StyleDefs(46)  =   "Splits(0).Columns(4).Style:id=54,.parent=13,.bgcolor=&HFFF1D9&"
         _StyleDefs(47)  =   "Splits(0).Columns(4).HeadingStyle:id=51,.parent=14"
         _StyleDefs(48)  =   "Splits(0).Columns(4).FooterStyle:id=52,.parent=15"
         _StyleDefs(49)  =   "Splits(0).Columns(4).EditorStyle:id=53,.parent=17"
         _StyleDefs(50)  =   "Splits(0).Columns(5).Style:id=58,.parent=13,.bgcolor=&HFFF1D9&"
         _StyleDefs(51)  =   "Splits(0).Columns(5).HeadingStyle:id=55,.parent=14"
         _StyleDefs(52)  =   "Splits(0).Columns(5).FooterStyle:id=56,.parent=15"
         _StyleDefs(53)  =   "Splits(0).Columns(5).EditorStyle:id=57,.parent=17"
         _StyleDefs(54)  =   "Splits(0).Columns(6).Style:id=62,.parent=13,.bgcolor=&HBFECFF&"
         _StyleDefs(55)  =   "Splits(0).Columns(6).HeadingStyle:id=59,.parent=14"
         _StyleDefs(56)  =   "Splits(0).Columns(6).FooterStyle:id=60,.parent=15"
         _StyleDefs(57)  =   "Splits(0).Columns(6).EditorStyle:id=61,.parent=17"
         _StyleDefs(58)  =   "Splits(0).Columns(7).Style:id=66,.parent=13"
         _StyleDefs(59)  =   "Splits(0).Columns(7).HeadingStyle:id=63,.parent=14"
         _StyleDefs(60)  =   "Splits(0).Columns(7).FooterStyle:id=64,.parent=15"
         _StyleDefs(61)  =   "Splits(0).Columns(7).EditorStyle:id=65,.parent=17"
         _StyleDefs(62)  =   "Splits(0).Columns(8).Style:id=70,.parent=13"
         _StyleDefs(63)  =   "Splits(0).Columns(8).HeadingStyle:id=67,.parent=14"
         _StyleDefs(64)  =   "Splits(0).Columns(8).FooterStyle:id=68,.parent=15"
         _StyleDefs(65)  =   "Splits(0).Columns(8).EditorStyle:id=69,.parent=17"
         _StyleDefs(66)  =   "Splits(0).Columns(9).Style:id=74,.parent=13"
         _StyleDefs(67)  =   "Splits(0).Columns(9).HeadingStyle:id=71,.parent=14"
         _StyleDefs(68)  =   "Splits(0).Columns(9).FooterStyle:id=72,.parent=15"
         _StyleDefs(69)  =   "Splits(0).Columns(9).EditorStyle:id=73,.parent=17"
         _StyleDefs(70)  =   "Named:id=33:Normal"
         _StyleDefs(71)  =   ":id=33,.parent=0"
         _StyleDefs(72)  =   "Named:id=34:Heading"
         _StyleDefs(73)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(74)  =   ":id=34,.wraptext=-1"
         _StyleDefs(75)  =   "Named:id=35:Footing"
         _StyleDefs(76)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(77)  =   "Named:id=36:Selected"
         _StyleDefs(78)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(79)  =   "Named:id=37:Caption"
         _StyleDefs(80)  =   ":id=37,.parent=34,.alignment=2"
         _StyleDefs(81)  =   "Named:id=38:HighlightRow"
         _StyleDefs(82)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(83)  =   "Named:id=39:EvenRow"
         _StyleDefs(84)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
         _StyleDefs(85)  =   "Named:id=40:OddRow"
         _StyleDefs(86)  =   ":id=40,.parent=33"
         _StyleDefs(87)  =   "Named:id=41:RecordSelector"
         _StyleDefs(88)  =   ":id=41,.parent=34"
         _StyleDefs(89)  =   "Named:id=42:FilterBar"
         _StyleDefs(90)  =   ":id=42,.parent=33"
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
      Begin VB.Frame FraDetSin 
         Caption         =   "Detalle de Factura"
         Enabled         =   0   'False
         Height          =   5565
         Left            =   60
         TabIndex        =   103
         Top             =   4500
         Width           =   4575
         Begin VB.TextBox TxtDetSinNum 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF1D9&
            Height          =   315
            Left            =   1230
            TabIndex        =   111
            Top             =   2160
            Width           =   945
         End
         Begin MSAdodcLib.Adodc AdoSiniestros 
            Height          =   330
            Left            =   2010
            Top             =   4680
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
            TabIndex        =   104
            Top             =   210
            Width           =   1785
            _Version        =   65536
            _ExtentX        =   3149
            _ExtentY        =   556
            Caption         =   "Form14.frx":2584
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            DropDown        =   "Form14.frx":25E9
            Key             =   "Form14.frx":2607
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
            TabIndex        =   105
            Top             =   570
            Width           =   945
         End
         Begin VB.TextBox TxtDetSinHor 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00BFECFF&
            Height          =   315
            Left            =   1260
            TabIndex        =   108
            Top             =   1410
            Width           =   945
         End
         Begin VB.TextBox TxtDetSinMan 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00BFECFF&
            Height          =   315
            Left            =   1230
            TabIndex        =   106
            Top             =   1020
            Width           =   945
         End
         Begin VB.TextBox TxtDetSinDtoMan 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00BFECFF&
            Height          =   315
            Left            =   3360
            TabIndex        =   107
            Top             =   1140
            Width           =   945
         End
         Begin VB.TextBox TxtDetSinPie 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF1D9&
            Height          =   315
            Left            =   1230
            TabIndex        =   109
            Top             =   1800
            Width           =   945
         End
         Begin VB.TextBox TxtDetSinDtoPie 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF1D9&
            Height          =   315
            Left            =   3360
            TabIndex        =   110
            Top             =   1980
            Width           =   945
         End
         Begin VB.TextBox TxtDetSinRep 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Height          =   315
            Left            =   1230
            TabIndex        =   112
            Top             =   2550
            Width           =   945
         End
         Begin VB.TextBox TxtDetSinBase 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Height          =   315
            Left            =   3360
            TabIndex        =   113
            Top             =   2550
            Width           =   945
         End
         Begin VB.Line Line5 
            X1              =   120
            X2              =   4440
            Y1              =   930
            Y2              =   930
         End
         Begin VB.Line Line4 
            X1              =   90
            X2              =   4410
            Y1              =   1740
            Y2              =   1740
         End
         Begin VB.Line Line3 
            X1              =   120
            X2              =   4440
            Y1              =   2490
            Y2              =   2490
         End
         Begin VB.Label Label37 
            Alignment       =   1  'Right Justify
            Caption         =   "Nº Piezas"
            Height          =   255
            Left            =   240
            TabIndex        =   46
            Top             =   2250
            Width           =   945
         End
         Begin VB.Label Label26 
            Alignment       =   1  'Right Justify
            Caption         =   "Nº Autorización"
            Height          =   255
            Left            =   510
            TabIndex        =   123
            Top             =   330
            Width           =   1125
         End
         Begin VB.Label Label27 
            Alignment       =   1  'Right Justify
            Caption         =   "Dto"
            Height          =   255
            Left            =   690
            TabIndex        =   122
            Top             =   660
            Width           =   915
         End
         Begin VB.Label Label28 
            Alignment       =   1  'Right Justify
            Caption         =   "Nº Horas"
            Height          =   255
            Left            =   480
            TabIndex        =   121
            Top             =   1470
            Width           =   705
         End
         Begin VB.Label Label29 
            Alignment       =   1  'Right Justify
            Caption         =   "Mano de Obra"
            Height          =   255
            Left            =   60
            TabIndex        =   120
            Top             =   1140
            Width           =   1125
         End
         Begin VB.Label Label30 
            Alignment       =   1  'Right Justify
            Caption         =   "Dto MO"
            Height          =   255
            Left            =   2610
            TabIndex        =   119
            Top             =   1230
            Width           =   705
         End
         Begin VB.Label Label31 
            Alignment       =   1  'Right Justify
            Caption         =   "Piezas"
            Height          =   255
            Left            =   60
            TabIndex        =   118
            Top             =   1890
            Width           =   1125
         End
         Begin VB.Label Label32 
            Alignment       =   1  'Right Justify
            Caption         =   "Dto Piezas"
            Height          =   255
            Left            =   2490
            TabIndex        =   117
            Top             =   2070
            Width           =   855
         End
         Begin VB.Label Label33 
            Alignment       =   1  'Right Justify
            Caption         =   "Reparacion"
            Height          =   255
            Left            =   270
            TabIndex        =   116
            Top             =   2670
            Width           =   915
         End
         Begin VB.Label Label34 
            Alignment       =   1  'Right Justify
            Caption         =   "Importe Base"
            Height          =   255
            Left            =   2310
            TabIndex        =   115
            Top             =   2670
            Width           =   1005
         End
      End
      Begin VB.CommandButton CmdSinCancelar 
         Enabled         =   0   'False
         Height          =   400
         Left            =   3660
         Style           =   1  'Graphical
         TabIndex        =   31
         ToolTipText     =   "Cancelar"
         Top             =   390
         Width           =   400
      End
      Begin VB.CommandButton CmdSinAceptar 
         Enabled         =   0   'False
         Height          =   400
         Left            =   3270
         Style           =   1  'Graphical
         TabIndex        =   30
         ToolTipText     =   "Aceptar"
         Top             =   390
         Width           =   400
      End
      Begin VB.CommandButton CmdDetSinCancelar 
         Enabled         =   0   'False
         Height          =   315
         Left            =   4200
         Style           =   1  'Graphical
         TabIndex        =   34
         ToolTipText     =   "Cancelar"
         Top             =   4170
         Width           =   315
      End
      Begin VB.CommandButton CmdDetSinModificar 
         Enabled         =   0   'False
         Height          =   315
         Left            =   3510
         Style           =   1  'Graphical
         TabIndex        =   33
         ToolTipText     =   "Modificacion de Detalle"
         Top             =   4170
         Width           =   315
      End
      Begin VB.CommandButton CmdDetSinBaja 
         Enabled         =   0   'False
         Height          =   315
         Left            =   3210
         Style           =   1  'Graphical
         TabIndex        =   32
         ToolTipText     =   "Baja de Detalle"
         Top             =   4170
         Width           =   315
      End
      Begin VB.CommandButton CmdDetSinAlta 
         Enabled         =   0   'False
         Height          =   315
         Left            =   2910
         Style           =   1  'Graphical
         TabIndex        =   29
         ToolTipText     =   "Alta de Detalle"
         Top             =   4170
         Width           =   315
      End
      Begin VB.CommandButton CmdDetSinAceptar 
         Enabled         =   0   'False
         Height          =   315
         Left            =   3900
         Style           =   1  'Graphical
         TabIndex        =   114
         ToolTipText     =   "Aceptar"
         Top             =   4170
         Width           =   315
      End
      Begin VB.CommandButton CmdDetCancelar 
         Height          =   315
         Left            =   -70770
         Style           =   1  'Graphical
         TabIndex        =   14
         ToolTipText     =   "Cancelar"
         Top             =   4440
         Width           =   315
      End
      Begin VB.CommandButton CmdDetModificacion 
         Height          =   315
         Left            =   -71460
         Style           =   1  'Graphical
         TabIndex        =   12
         ToolTipText     =   "Modificacion de Detalle"
         Top             =   4440
         Width           =   315
      End
      Begin VB.CommandButton CmdDetBaja 
         Height          =   315
         Left            =   -71760
         Style           =   1  'Graphical
         TabIndex        =   11
         ToolTipText     =   "Baja de Detalle"
         Top             =   4440
         Width           =   315
      End
      Begin VB.CommandButton CmdDetAceptar 
         Height          =   315
         Left            =   -71070
         Style           =   1  'Graphical
         TabIndex        =   13
         ToolTipText     =   "Aceptar"
         Top             =   4440
         Width           =   315
      End
      Begin VB.CommandButton CmdDetAlta 
         Height          =   315
         Left            =   -72060
         Style           =   1  'Graphical
         TabIndex        =   10
         ToolTipText     =   "Alta de Detalle"
         Top             =   4440
         Width           =   315
      End
      Begin VB.CommandButton CmdSinApartar 
         Enabled         =   0   'False
         Height          =   400
         Left            =   4140
         Style           =   1  'Graphical
         TabIndex        =   44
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
         Height          =   2145
         Left            =   -74940
         TabIndex        =   83
         Top             =   540
         Width           =   4575
         Begin VB.CommandButton CmdMaeEmpresas3 
            Height          =   315
            Left            =   3330
            Picture         =   "Form14.frx":264B
            Style           =   1  'Graphical
            TabIndex        =   51
            ToolTipText     =   "Seleccionar Empresa y Nif/Cif"
            Top             =   330
            Width           =   315
         End
         Begin VB.CommandButton CmdVerConsulta 
            Caption         =   "Ver"
            Enabled         =   0   'False
            Height          =   555
            Left            =   3750
            Picture         =   "Form14.frx":2795
            Style           =   1  'Graphical
            TabIndex        =   40
            ToolTipText     =   "Ver la Factura seleccionada"
            Top             =   1530
            Width           =   735
         End
         Begin VB.OptionButton OptTipo 
            Caption         =   "Siniestros"
            Height          =   195
            Index           =   1
            Left            =   2250
            TabIndex        =   38
            Top             =   1860
            Width           =   1095
         End
         Begin VB.OptionButton OptTipo 
            Caption         =   "Mantenimientos"
            Height          =   195
            Index           =   0
            Left            =   720
            TabIndex        =   37
            Top             =   1860
            Value           =   -1  'True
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
            Left            =   1440
            TabIndex        =   36
            Top             =   720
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
            Left            =   1440
            TabIndex        =   35
            Top             =   330
            Width           =   1845
         End
         Begin VB.CommandButton CmdBuscar 
            Caption         =   "Buscar"
            Height          =   585
            Left            =   3780
            Picture         =   "Form14.frx":305F
            Style           =   1  'Graphical
            TabIndex        =   39
            ToolTipText     =   "Realizar búsqueda según parámetros"
            Top             =   180
            Width           =   700
         End
         Begin TDBDate6Ctl.TDBDate TxtConFecDes 
            Height          =   315
            Left            =   1440
            TabIndex        =   124
            Top             =   1080
            Width           =   1155
            _Version        =   65536
            _ExtentX        =   2037
            _ExtentY        =   556
            Calendar        =   "Form14.frx":35E9
            Caption         =   "Form14.frx":36EC
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            DropDown        =   "Form14.frx":3751
            Keys            =   "Form14.frx":376F
            Spin            =   "Form14.frx":37CD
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
            TabIndex        =   126
            Top             =   1440
            Width           =   1155
            _Version        =   65536
            _ExtentX        =   2037
            _ExtentY        =   556
            Calendar        =   "Form14.frx":37F5
            Caption         =   "Form14.frx":38F8
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            DropDown        =   "Form14.frx":395D
            Keys            =   "Form14.frx":397B
            Spin            =   "Form14.frx":39D9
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
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   270
            TabIndex        =   127
            Top             =   1500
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
            TabIndex        =   125
            Top             =   1140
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
            Left            =   270
            TabIndex        =   85
            Top             =   810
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
            Left            =   930
            TabIndex        =   84
            Top             =   420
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
      Begin TrueOleDBGrid80.TDBGrid GrdConsultas 
         Bindings        =   "Form14.frx":3A01
         Height          =   7275
         Left            =   -74970
         TabIndex        =   82
         Top             =   2760
         Width           =   4605
         _ExtentX        =   8123
         _ExtentY        =   12832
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
         Columns(3).Caption=   "TOTAL"
         Columns(3).DataField=   "TOTAL"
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
         Splits(0)._ColumnProps(8)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(9)=   "Column(2).Width=2725"
         Splits(0)._ColumnProps(10)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(11)=   "Column(2)._WidthInPix=2646"
         Splits(0)._ColumnProps(12)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(13)=   "Column(3).Width=2725"
         Splits(0)._ColumnProps(14)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(15)=   "Column(3)._WidthInPix=2646"
         Splits(0)._ColumnProps(16)=   "Column(3).Order=4"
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
         _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=44,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(5)   =   ":id=0,.fontname=Tahoma"
         _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bgcolor=&H80000018&"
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
         _StyleDefs(46)  =   "Named:id=33:Normal"
         _StyleDefs(47)  =   ":id=33,.parent=0"
         _StyleDefs(48)  =   "Named:id=34:Heading"
         _StyleDefs(49)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(50)  =   ":id=34,.wraptext=-1"
         _StyleDefs(51)  =   "Named:id=35:Footing"
         _StyleDefs(52)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(53)  =   "Named:id=36:Selected"
         _StyleDefs(54)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(55)  =   "Named:id=37:Caption"
         _StyleDefs(56)  =   ":id=37,.parent=34,.alignment=2"
         _StyleDefs(57)  =   "Named:id=38:HighlightRow"
         _StyleDefs(58)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(59)  =   "Named:id=39:EvenRow"
         _StyleDefs(60)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
         _StyleDefs(61)  =   "Named:id=40:OddRow"
         _StyleDefs(62)  =   ":id=40,.parent=33"
         _StyleDefs(63)  =   "Named:id=41:RecordSelector"
         _StyleDefs(64)  =   ":id=41,.parent=34"
         _StyleDefs(65)  =   "Named:id=42:FilterBar"
         _StyleDefs(66)  =   ":id=42,.parent=33"
      End
      Begin VB.CommandButton Command1 
         Caption         =   "Command1"
         Height          =   255
         Left            =   1590
         TabIndex        =   80
         Top             =   -480
         Width           =   285
      End
      Begin VB.CommandButton CmdSinModificar 
         Height          =   400
         Left            =   2820
         Style           =   1  'Graphical
         TabIndex        =   43
         ToolTipText     =   "Modificación de Factura"
         Top             =   390
         Width           =   400
      End
      Begin VB.CommandButton CmdSinBaja 
         Height          =   400
         Left            =   2430
         Style           =   1  'Graphical
         TabIndex        =   42
         ToolTipText     =   "Baja de Factura"
         Top             =   390
         Width           =   400
      End
      Begin VB.CommandButton CmdManCancelar 
         Height          =   400
         Left            =   -71340
         Style           =   1  'Graphical
         TabIndex        =   9
         ToolTipText     =   "Cancelar"
         Top             =   540
         Width           =   400
      End
      Begin VB.CommandButton CmdManModificar 
         Height          =   400
         Left            =   -72180
         Style           =   1  'Graphical
         TabIndex        =   59
         ToolTipText     =   "Modificación de Factura"
         Top             =   540
         Width           =   400
      End
      Begin VB.CommandButton CmdManBaja 
         Height          =   400
         Left            =   -72570
         Style           =   1  'Graphical
         TabIndex        =   60
         ToolTipText     =   "Baja de Factura"
         Top             =   540
         Width           =   400
      End
      Begin VB.Frame FraCabMantenimiento 
         Caption         =   "Cabecera de Factura"
         Enabled         =   0   'False
         Height          =   3405
         Left            =   -74940
         TabIndex        =   69
         Top             =   960
         Width           =   4575
         Begin VB.TextBox TxtFacIva 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Height          =   315
            Left            =   3360
            TabIndex        =   6
            Top             =   2280
            Width           =   945
         End
         Begin VB.TextBox TxtFacTotal 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Height          =   315
            Left            =   1350
            TabIndex        =   5
            Top             =   2280
            Width           =   945
         End
         Begin VB.TextBox TxtFacBase 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Height          =   315
            Left            =   1350
            TabIndex        =   3
            Top             =   1830
            Width           =   945
         End
         Begin VB.CommandButton CmdMaeEmpresas 
            Enabled         =   0   'False
            Height          =   315
            Left            =   3390
            Picture         =   "Form14.frx":3A1C
            Style           =   1  'Graphical
            TabIndex        =   100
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
            TabIndex        =   99
            TabStop         =   0   'False
            Top             =   270
            Width           =   1965
         End
         Begin VB.ComboBox CmbIva 
            BackColor       =   &H00C0FFFF&
            Height          =   315
            ItemData        =   "Form14.frx":3B66
            Left            =   3360
            List            =   "Form14.frx":3B68
            TabIndex        =   4
            Top             =   1860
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
            TabIndex        =   7
            Top             =   2940
            Width           =   4365
         End
         Begin TDBDate6Ctl.TDBDate TxtFecFac 
            Height          =   315
            Left            =   1350
            TabIndex        =   0
            Top             =   630
            Width           =   1455
            _Version        =   65536
            _ExtentX        =   2566
            _ExtentY        =   556
            Calendar        =   "Form14.frx":3B6A
            Caption         =   "Form14.frx":3C6D
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            DropDown        =   "Form14.frx":3CD2
            Keys            =   "Form14.frx":3CF0
            Spin            =   "Form14.frx":3D4E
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
            TabIndex        =   2
            Top             =   1410
            Width           =   1965
            _Version        =   65536
            _ExtentX        =   3466
            _ExtentY        =   556
            Caption         =   "Form14.frx":3D76
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            DropDown        =   "Form14.frx":3DDB
            Key             =   "Form14.frx":3DF9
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
         Begin TDBText6Ctl.TDBText TxtFacAutorizacion 
            Height          =   315
            Left            =   1350
            TabIndex        =   1
            Top             =   1020
            Width           =   1965
            _Version        =   65536
            _ExtentX        =   3466
            _ExtentY        =   556
            Caption         =   "Form14.frx":3E3D
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            DropDown        =   "Form14.frx":3EA2
            Key             =   "Form14.frx":3EC0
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
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            Caption         =   "NIF"
            Height          =   255
            Left            =   900
            TabIndex        =   78
            Top             =   330
            Width           =   375
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            Caption         =   "Nº Factura"
            Height          =   255
            Left            =   480
            TabIndex        =   77
            Top             =   1530
            Width           =   795
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            Caption         =   "Fecha"
            Height          =   255
            Left            =   810
            TabIndex        =   76
            Top             =   720
            Width           =   465
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            Caption         =   "% IVA"
            Height          =   255
            Left            =   2820
            TabIndex        =   75
            Top             =   1980
            Width           =   495
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            Caption         =   "Importe Base"
            Height          =   255
            Left            =   300
            TabIndex        =   74
            Top             =   1950
            Width           =   1005
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            Caption         =   "Importe Iva"
            Height          =   255
            Left            =   2370
            TabIndex        =   73
            Top             =   2340
            Width           =   915
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            Caption         =   "Importe Total"
            Height          =   255
            Left            =   300
            TabIndex        =   72
            Top             =   2370
            Width           =   975
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            Caption         =   "Descripción"
            Height          =   255
            Left            =   60
            TabIndex        =   71
            Top             =   2640
            Width           =   885
         End
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            Caption         =   "Nº Autorización"
            Height          =   255
            Left            =   120
            TabIndex        =   70
            Top             =   1140
            Width           =   1185
         End
      End
      Begin VB.Frame FraCabSin 
         Caption         =   "Cabecera de Factura"
         Height          =   3285
         Left            =   60
         TabIndex        =   68
         Top             =   810
         Width           =   4575
         Begin VB.TextBox TxtSinIva 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Height          =   315
            Left            =   3360
            TabIndex        =   26
            Top             =   2010
            Width           =   945
         End
         Begin VB.TextBox TxtSinTot 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Height          =   315
            Left            =   1350
            TabIndex        =   27
            Top             =   2400
            Width           =   945
         End
         Begin VB.TextBox TxtSinDto 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Height          =   315
            Left            =   1350
            TabIndex        =   25
            Top             =   2040
            Width           =   945
         End
         Begin VB.TextBox TxtSinBase 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Height          =   315
            Left            =   1350
            TabIndex        =   23
            Top             =   1680
            Width           =   945
         End
         Begin VB.CommandButton CmdMaeEmpresas2 
            Enabled         =   0   'False
            Height          =   315
            Left            =   3360
            Picture         =   "Form14.frx":3F04
            Style           =   1  'Graphical
            TabIndex        =   102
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
            TabIndex        =   101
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
            Left            =   60
            MaxLength       =   30
            ScrollBars      =   2  'Vertical
            TabIndex        =   28
            Top             =   2940
            Width           =   4365
         End
         Begin VB.ComboBox CmbSinIva 
            BackColor       =   &H00C0FFFF&
            Height          =   315
            ItemData        =   "Form14.frx":404E
            Left            =   3360
            List            =   "Form14.frx":4050
            TabIndex        =   24
            Top             =   1620
            Width           =   705
         End
         Begin TDBDate6Ctl.TDBDate TxtSinFec 
            Height          =   315
            Left            =   1350
            TabIndex        =   20
            Top             =   600
            Width           =   1485
            _Version        =   65536
            _ExtentX        =   2619
            _ExtentY        =   556
            Calendar        =   "Form14.frx":4052
            Caption         =   "Form14.frx":4155
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            DropDown        =   "Form14.frx":41BA
            Keys            =   "Form14.frx":41D8
            Spin            =   "Form14.frx":4236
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
            TabIndex        =   22
            Top             =   1290
            Width           =   1965
            _Version        =   65536
            _ExtentX        =   3466
            _ExtentY        =   556
            Caption         =   "Form14.frx":425E
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            DropDown        =   "Form14.frx":42C3
            Key             =   "Form14.frx":42E1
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
         Begin TDBText6Ctl.TDBText TxtSinAut 
            Height          =   285
            Left            =   1350
            TabIndex        =   21
            Top             =   960
            Width           =   1965
            _Version        =   65536
            _ExtentX        =   3466
            _ExtentY        =   503
            Caption         =   "Form14.frx":4325
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            DropDown        =   "Form14.frx":438A
            Key             =   "Form14.frx":43A8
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
         Begin VB.Label Label25 
            Alignment       =   1  'Right Justify
            Caption         =   "Dto"
            Height          =   255
            Left            =   390
            TabIndex        =   95
            Top             =   2160
            Width           =   915
         End
         Begin VB.Label Label24 
            Alignment       =   1  'Right Justify
            Caption         =   "Nº Autorización"
            Height          =   255
            Left            =   150
            TabIndex        =   94
            Top             =   1050
            Width           =   1185
         End
         Begin VB.Label Label23 
            Alignment       =   1  'Right Justify
            Caption         =   "Descripción"
            Height          =   255
            Left            =   30
            TabIndex        =   93
            Top             =   2730
            Width           =   885
         End
         Begin VB.Label Label22 
            Alignment       =   1  'Right Justify
            Caption         =   "Importe Total"
            Height          =   255
            Left            =   330
            TabIndex        =   92
            Top             =   2520
            Width           =   975
         End
         Begin VB.Label Label21 
            Alignment       =   1  'Right Justify
            Caption         =   "Importe Iva"
            Height          =   255
            Left            =   2400
            TabIndex        =   91
            Top             =   2100
            Width           =   915
         End
         Begin VB.Label Label20 
            Alignment       =   1  'Right Justify
            Caption         =   "Importe Base"
            Height          =   255
            Left            =   300
            TabIndex        =   90
            Top             =   1800
            Width           =   1005
         End
         Begin VB.Label Label19 
            Alignment       =   1  'Right Justify
            Caption         =   "% IVA"
            Height          =   255
            Left            =   2820
            TabIndex        =   89
            Top             =   1740
            Width           =   495
         End
         Begin VB.Label Label18 
            Alignment       =   1  'Right Justify
            Caption         =   "Fecha"
            Height          =   255
            Left            =   810
            TabIndex        =   88
            Top             =   660
            Width           =   465
         End
         Begin VB.Label Label17 
            Alignment       =   1  'Right Justify
            Caption         =   "Nº Factura"
            Height          =   255
            Left            =   510
            TabIndex        =   87
            Top             =   1410
            Width           =   795
         End
         Begin VB.Label Label16 
            Alignment       =   1  'Right Justify
            Caption         =   "NIF"
            Height          =   255
            Left            =   900
            TabIndex        =   86
            Top             =   300
            Width           =   375
         End
      End
      Begin VB.Frame FraDetMantenimiento 
         Caption         =   "Detalle de Factura"
         Enabled         =   0   'False
         Height          =   5295
         Left            =   -74940
         TabIndex        =   62
         Top             =   4710
         Width           =   4575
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
            TabIndex        =   16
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
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   1260
            Width           =   4365
         End
         Begin VB.CommandButton CmdDesglose 
            Enabled         =   0   'False
            Height          =   315
            Left            =   2490
            Style           =   1  'Graphical
            TabIndex        =   17
            ToolTipText     =   "Seleccionar Desglose"
            Top             =   690
            Width           =   315
         End
         Begin MSAdodcLib.Adodc AdoMantenimiento 
            Height          =   345
            Left            =   2580
            Top             =   4440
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
            Bindings        =   "Form14.frx":43EC
            Height          =   3075
            Left            =   30
            TabIndex        =   63
            Top             =   2100
            Width           =   4485
            _ExtentX        =   7911
            _ExtentY        =   5424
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
            Splits(0)._ColumnProps(8)=   "Column(1).Order=2"
            Splits(0)._ColumnProps(9)=   "Column(2).Width=2725"
            Splits(0)._ColumnProps(10)=   "Column(2).DividerColor=0"
            Splits(0)._ColumnProps(11)=   "Column(2)._WidthInPix=2646"
            Splits(0)._ColumnProps(12)=   "Column(2).Order=3"
            Splits(0)._ColumnProps(13)=   "Column(3).Width=2725"
            Splits(0)._ColumnProps(14)=   "Column(3).DividerColor=0"
            Splits(0)._ColumnProps(15)=   "Column(3)._WidthInPix=2646"
            Splits(0)._ColumnProps(16)=   "Column(3).Order=4"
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
            _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bgcolor=&H80000018&"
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
            _StyleDefs(46)  =   "Named:id=33:Normal"
            _StyleDefs(47)  =   ":id=33,.parent=0"
            _StyleDefs(48)  =   "Named:id=34:Heading"
            _StyleDefs(49)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(50)  =   ":id=34,.wraptext=-1"
            _StyleDefs(51)  =   "Named:id=35:Footing"
            _StyleDefs(52)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(53)  =   "Named:id=36:Selected"
            _StyleDefs(54)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
            _StyleDefs(55)  =   "Named:id=37:Caption"
            _StyleDefs(56)  =   ":id=37,.parent=34,.alignment=2"
            _StyleDefs(57)  =   "Named:id=38:HighlightRow"
            _StyleDefs(58)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
            _StyleDefs(59)  =   "Named:id=39:EvenRow"
            _StyleDefs(60)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
            _StyleDefs(61)  =   "Named:id=40:OddRow"
            _StyleDefs(62)  =   ":id=40,.parent=33"
            _StyleDefs(63)  =   "Named:id=41:RecordSelector"
            _StyleDefs(64)  =   ":id=41,.parent=34"
            _StyleDefs(65)  =   "Named:id=42:FilterBar"
            _StyleDefs(66)  =   ":id=42,.parent=33"
         End
         Begin TDBText6Ctl.TDBText TxtDetAutorizacion 
            Height          =   315
            Left            =   1470
            TabIndex        =   15
            Top             =   180
            Width           =   1875
            _Version        =   65536
            _ExtentX        =   3307
            _ExtentY        =   556
            Caption         =   "Form14.frx":440B
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            DropDown        =   "Form14.frx":4470
            Key             =   "Form14.frx":448E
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
         Begin TDBNumber6Ctl.TDBNumber TxtDetBase 
            Height          =   315
            Left            =   1440
            TabIndex        =   19
            Top             =   1710
            Width           =   945
            _Version        =   65536
            _ExtentX        =   1667
            _ExtentY        =   556
            Calculator      =   "Form14.frx":44D2
            Caption         =   "Form14.frx":44F2
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            DropDown        =   "Form14.frx":4557
            Keys            =   "Form14.frx":4575
            Spin            =   "Form14.frx":45BF
            AlignHorizontal =   1
            AlignVertical   =   0
            Appearance      =   1
            BackColor       =   12648447
            BorderStyle     =   1
            BtnPositioning  =   0
            ClipMode        =   0
            ClearAction     =   0
            DecimalPoint    =   ","
            DisplayFormat   =   "#####0.00"
            EditMode        =   0
            Enabled         =   -1
            ErrorBeep       =   0
            ForeColor       =   -2147483640
            Format          =   "#####0.00"
            HighlightText   =   0
            MarginBottom    =   1
            MarginLeft      =   1
            MarginRight     =   1
            MarginTop       =   1
            MaxValue        =   100000
            MinValue        =   0
            MousePointer    =   0
            MoveOnLRKey     =   0
            NegativeColor   =   255
            OLEDragMode     =   0
            OLEDropMode     =   0
            ReadOnly        =   0
            Separator       =   "."
            ShowContextMenu =   -1
            ValueVT         =   104988673
            Value           =   0
            MaxValueVT      =   5
            MinValueVT      =   5
         End
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            Caption         =   "Nº Autorización"
            Height          =   255
            Left            =   210
            TabIndex        =   67
            Top             =   300
            Width           =   1185
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            Caption         =   "Cod Desglose"
            Height          =   255
            Left            =   390
            TabIndex        =   66
            Top             =   780
            Width           =   1005
         End
         Begin VB.Label Label13 
            Alignment       =   1  'Right Justify
            Caption         =   "Descripción"
            Height          =   255
            Left            =   30
            TabIndex        =   65
            Top             =   1020
            Width           =   885
         End
         Begin VB.Line Line1 
            X1              =   120
            X2              =   4500
            Y1              =   570
            Y2              =   570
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
            Left            =   390
            TabIndex        =   64
            Top             =   1830
            Width           =   1005
         End
      End
      Begin VB.CommandButton CmdManAlta 
         Height          =   400
         Left            =   -72960
         Style           =   1  'Graphical
         TabIndex        =   61
         ToolTipText     =   "Alta de Factura"
         Top             =   540
         Width           =   400
      End
      Begin VB.CommandButton CmdSinAlta 
         Height          =   400
         Left            =   2040
         Style           =   1  'Graphical
         TabIndex        =   41
         ToolTipText     =   "Alta de Factura"
         Top             =   390
         Width           =   400
      End
      Begin VB.CommandButton CmdManAceptar 
         Height          =   400
         Left            =   -71730
         Style           =   1  'Graphical
         TabIndex        =   8
         ToolTipText     =   "Aceptar"
         Top             =   540
         Width           =   400
      End
      Begin VB.CommandButton CmdManApartar 
         Height          =   400
         Left            =   -70860
         Style           =   1  'Graphical
         TabIndex        =   58
         ToolTipText     =   "Separar Factura por falta de datos o datos incorrectos"
         Top             =   540
         Width           =   400
      End
   End
End
Attribute VB_Name = "FrmFacturas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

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

Private Sub AdoFicheros_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
Dim Camino As String

    If Not AdoFicheros.Recordset.EOF Then
        If LCase(Right(AdoFicheros.Recordset.Fields("nombre"), 3)) = "tif" Then
            'Visualizamos el fichero a tratar
            Camino = Dir1.Path
            Camino = Camino & IIf(Right(Camino, 1) = "\", "", "\") & AdoFicheros.Recordset.Fields("nombre")
            AxView.Visualizar "Visualizador", Camino
        End If
    End If
End Sub

Private Sub AdoMantenimiento_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
 On Error Resume Next
    ACajasDetMant
End Sub

Private Sub ChkZoom_Click()
    If ChkZoom.Value = Unchecked Then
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

Private Sub CmdAyuda_Click(Index As Integer)
    FrmAyuda.Show vbModal
End Sub

Private Sub CmdBuscar_Click()
 Dim Sql                As String
     
    If OptTipo(0) Then
        Sql = "SELECT * FROM FACTURAS_MANTENIMIENTO WHERE NIF LIKE '%" & TxtConNif & "%' AND " & _
              "NUM_FACTURA LIKE '%" & TxtConNum & "%' "
    Else
        Sql = "SELECT * FROM FACTURAS_SINIESTRO WHERE NIF LIKE '%" & TxtConNif & "%' AND " & _
              "NUM_FACTURA LIKE '%" & TxtConNum & "%' "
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
End Sub

Private Sub CmdDesglose_Click()
    FrmCodigoDesglose.Show vbModal
    TxtDetBase.SetFocus
End Sub

Private Sub CmdDetAceptar_Click()
    Select Case AccionDetMan
        Case "Alta"
            If ObligatoriosDetMan = "" Then
                IdDetalleMantenimiento = ObjHerramientas.FunAutoNumerico("DETALLES_MANTENIMIENTO")
                If IdDetalleMantenimiento = -1 Then
                    MsgBox "No se puede realizar el Alta del detalle de Factura por concurrencia de usuarios, inténtelo de nuevo", vbInformation, "Vuelva a intentarlo"
                Else
                    AltaDetMan
                    ModoReposoDetallesMantenimiento
                    CargaGrdMantenimiento IdFacturaMantenimiento
                End If
            Else
                MsgBox "No puede dejar en blanco el campo: " & ObligatoriosDetMan, vbInformation, "Introduzca valor"
            End If
        Case "Modificacion"
            If ObligatoriosDetMan = "" Then
                ModifDetMant
                ModoReposoDetallesMantenimiento
                CargaGrdMantenimiento AdoConsultas.Recordset.Fields("IDFACTURA")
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
   
    Sql = "INSERT INTO DETALLES_MANTENIMIENTO (IDDETALLE,IDFACTURA,NUM_AUTORIZACION,COD_DESGLOSE,DESCRIPCION," & _
          "DTO,BASE) VALUES (" & IdDetalleMantenimiento & "," & IdFacturaMantenimiento & ",'" & _
          TxtDetAutorizacion & "'," & TxtDetCodDesglose & ",'" & TxtDetDescripcion & "'," & Dto & "," & _
          Replace(TxtDetBase, ",", ".") & ")"
    Cn.Execute Sql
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
 
    IdDetalleMantenimiento = ObjHerramientas.FunAutoNumerico("DETALLES_MANTENIMIENTO")
    If IdDetalleMantenimiento = -1 Then
        MsgBox "No puede iniciar el Alta por concurrencia de Usuarios,vuelva a intentarlo", vbInformation, "Inténtelo de Nuevo"
    Else
        ModoEdicionDetallesMantenimiento
        'LimpiarDetMant
        TxtDetAutorizacion = TxtFacAutorizacion
        CmdDesglose_Click
        AccionDetMan = "Alta"
    End If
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
    End If
End Sub

Private Sub CmdDetCancelar_Click()
    LimpiarDetMant
    ModoReposoDetallesMantenimiento
End Sub

Private Sub CmdDetModificacion_Click()
     If AdoMantenimiento.Recordset.EOF Then
        MsgBox "No hay ningún registro seleccionado para poder ser borrado", vbInformation, "No se puede realizar el borrado"
        Exit Sub
    End If
    ModoEdicionDetallesMantenimiento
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
    FrmExportacion.Show vbModal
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
    Select Case AccionMant
        Case "Alta"
            If ObligadosCabeceraMant = "" Then
                If AdoMantenimiento.Recordset.RecordCount = 0 Then
                    If MsgBox("La Factura no tiene lineas de detalle, ¿Desea registrarla de todos modos?", vbQuestion + vbYesNo, "Factura sin Detalles") = vbYes Then
                        IndexarFactura
                        AltaMantenimiento
                        ModoReposoMantenimiento
                        LimpiarMantenimiento
                        LimpiarDetMant
                        IdFacturaMantenimiento = -1
                        CargaGrdMantenimiento -1
                    End If
                Else
                    IndexarFactura
                    AltaMantenimiento
                    ModoReposoMantenimiento
                    LimpiarMantenimiento
                    LimpiarDetMant
                    CargaGrdMantenimiento -1
                    IdFacturaMantenimiento = -1
                End If
            Else
               MsgBox "No puede dejar en blanco el campo: " & ObligadosCabeceraMant, vbInformation, "Introduzca valor"
            End If
        Case "Modificar"
            If ObligadosCabeceraMant = "" Then
                If AdoMantenimiento.Recordset.RecordCount = 0 Then
                    If MsgBox("La Factura no tiene lineas de detalle, ¿Desea registrarla de todos modos?", vbQuestion + vbYesNo, "Factura sin Detalles") = vbYes Then
                        CmdManAlta_Click
                        ModoReposoMantenimiento
                        IdFacturaMantenimiento = -1
                    End If
                Else
                    ModificacionMantenimiento
                    ModoReposoMantenimiento
                    IdFacturaMantenimiento = -1
                End If
            Else
               MsgBox "No puede dejar en blanco el campo: " & ObligadosCabeceraMant, vbInformation, "Introduzca valor"
            End If
    End Select
End Sub
Private Function ObligadosCabeceraMant() As String
 If TxtNif.Text = "" Then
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
 
        
        
        Dto = 0
        Descripcion = TxtFacDescripcion
        If Descripcion = "" Then Descripcion = "Factura de Mantenimiento"
        ObjHerramientas.SubCambiarCaracter FrmFacturas, "'", "´"
        
        Sql = "INSERT INTO FACTURAS_MANTENIMIENTO (IDFACTURA,NUM_AUTORIZACION,FECHA,NUM_FACTURA," & _
              "DESCRIPCION,IVA,BASE,DTO,IMPORTE_IVA,TOTAL,RECHAZADA,NIF) VALUES (" & _
              IdFacturaMantenimiento & ",'" & TxtFacAutorizacion & "','" & TxtFecFac & "','" & _
              TxtFacNumero & "','" & Descripcion & "'," & CmbIva.List(CmbIva.ListIndex) & _
              "," & Replace(TxtFacBase, ",", ".") & "," & Dto & "," & Replace(TxtFacIva, ",", ".") & "," & _
              Replace(TxtFacTotal, ",", ".") & ",'N','" & _
              TxtNif & "')"
        Cn.Execute Sql
    'Marcamos esta Factura como Terminada ("T")
    IdRuta = DameIdRuta
    Sql = "UPDATE FICHEROS SET ESTADO='T' WHERE IDRUTA=" & IdRuta & " AND LISTINDEX=" & File1.ListIndex
    Cn.Execute Sql
    'Pasamos a la siguiente
    File1.ListIndex = DameListIndex(DameIdRuta)
    If File1.ListIndex = -1 Then
        'No quedan Ficheros a Tratar en la Carpeta
        MsgBox "Todos los ficheros de esta carpeta han sido o estan siendo tratados y no queda ninguno por tratar", vbInformation, "No quedan Ficheros a tratar"
    End If
End Sub

Private Sub ModificacionMantenimiento()
'*** Modifcamos una Factura de Mantenimiento ***
 Dim Sql            As String
 Dim Descripcion    As String
 Dim IdNif          As Double
 
    Descripcion = TxtFacDescripcion
    If Descripcion = "" Then Descripcion = "Factura de Mantenimiento"
    ObjHerramientas.SubCambiarCaracter FrmFacturas, "'", "´"
    'ObjHerramientas.SubCambiarCaracter FrmFacturas, ",", "."
    Sql = "UPDATE FACTURAS_MANTENIMIENTO SET " & _
          "NUM_AUTORIZACION='" & TxtFacAutorizacion & "'," & _
          "FECHA='" & TxtFecFac & "'," & _
          "NUM_FACTURA='" & TxtFacNumero & "'," & _
          "DESCRIPCION='" & TxtFacDescripcion & "'," & _
          "IVA=" & CmbIva.List(CmbIva.ListIndex) & "," & _
          "BASE=" & Replace(TxtFacBase, ",", ".") & "," & _
          "IMPORTE_IVA=" & Replace(TxtFacIva, ",", ".") & "," & _
          "NIF='" & TxtNif & "'," & _
          "TOTAL=" & Replace(TxtFacTotal, ",", ".") & _
          " WHERE IDFACTURA=" & IdFacturaMantenimiento
    Cn.Execute Sql
    
End Sub

Private Sub CmdManAlta_Click()
 '*** Alta de Factura de Mantenimiento ***
       
    IdFacturaMantenimiento = ObjHerramientas.FunAutoNumerico("FACTURAS_MANTENIMIENTO")
    If IdFacturaMantenimiento = -1 Then
        MsgBox "No se puede iniciar el Alta por concurrencia de Usuarios, inténtelo de nuevo", vbInformation, "No se puede iniciar el Alta"
    Else
        'Tenemos un IdFactura válido, iniciamos el proceso de Alta
        'Vamos a ver si los ficheros son Tif
        If File1.ListCount > 0 Then
            If UCase(Right(File1.FileName, 3)) <> "TIF" Then
            'Si no es TIF nos vamos
            MsgBox "Los ficheros a tratar deben ser TIF, seleccione una carpeta con este tipo de Ficheros", vbInformation, "Ficheros no válidos"
            Exit Sub
        End If
   End If
        TxtNif = ""
        FrmEmpresas.PrpTipoFactura = "M"
        FrmEmpresas.Show vbModal
        ModoEdicionMantenimiento
        LimpiarMantenimiento
        TxtFecFac.SetFocus
        AccionMant = "Alta"
        CargaGrdMantenimiento IdFacturaMantenimiento
    End If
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
'*** Rechazamos una Factura ***
    FrmApartar.TxtTipo = "M"
    FrmApartar.PrpIdFactura = IdFacturaMantenimiento
    RutaFactura = File1.Path
    If Right(RutaFactura, 1) <> "\" Then RutaFactura = RutaFactura & "\"
    RutaFactura = RutaFactura & File1.FileName
    FrmApartar.PrpRutaFactura = RutaFactura
    FrmApartar.Show vbModal
    LimpiarMantenimiento
    ModoReposoMantenimiento
    CmdManAlta_Click
End Sub

Private Sub CmdManBaja_Click()
    If IdFacturaMantenimiento = -1 Then
        MsgBox "Para dar de baja una Factura debe tenerla cargada previamente", vbInformation, "No hay ninguna factura cargada"
    Else
     If MsgBox("¿Confirma la baja de la Factura: " & TxtFacDescripcion & "?", vbQuestion + vbYesNo, "Confirmación de Baja") = vbYes Then
        BajaMantenimiento
        LimpiarMantenimiento
        AxView.Visualizar "Navegador", Trim(File1.Path & File1.FileName)
        CmdBuscar_Click
        IdFacturaMantenimiento = -1
     End If
    End If
End Sub
Private Sub BajaMantenimiento()
'*** Damos de baja la Factura presentada en la pantalla ***
 Dim Sql                As String
    Sql = "DELETE FROM DETALLES_MANTENIMIENTO WHERE IDFACTURA=" & IdFacturaMantenimiento
    Cn.Execute Sql
    Sql = "DELETE FROM FACTURAS_MANTENIMIENTO WHERE IDFACTURA=" & IdFacturaMantenimiento
    Cn.Execute Sql
    IDOC.BorrarUD "VOL_MANTENIMIENTOS", IdFacturaMantenimiento, -1, 1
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
    If IdFacturaMantenimiento = -1 Then
        MsgBox "Para modificar una Factura debe tenerla cargada previamente", vbInformation, "No hay ninguna factura cargada"
    Else
        AccionMant = "Modificar"
        ModoEdicionMantenimiento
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
Dim RutaFactura             As String
'*** Apartamos la factura por un motivo expreso ***
    FrmApartar.TxtTipo = "S"
    FrmApartar.PrpIdFactura = IdFacturaSiniestro
    RutaFactura = File1.Path
    If Right(RutaFactura, 1) <> "\" Then RutaFactura = RutaFactura & "\"
    RutaFactura = RutaFactura & File1.FileName
    FrmApartar.PrpRutaFactura = RutaFactura
    FrmApartar.Show vbModal
    LimpiarSiniestro
    LimpìarDetSiniestro
    ModoReposoSiniestro
    CmdSinAlta_Click
End Sub

Private Sub CmdVerConsulta_Click()
 'On Error Resume Next
    If OptTipo(0) Then
        'Factura de mantenimientos
        ACajasMantenimiento
        IdFacturaMantenimiento = AdoConsultas.Recordset.Fields("IDFACTURA")
        AxView.Visualizar "Visualizador", IDOC.ImagenObjeto("VOL_MANTENIMIENTOS", AdoConsultas.Recordset.Fields("IDFACTURA"), 1)
        TabFacturas.Tab = 0
    Else
        'Factura de Siniestros
        ACajasSiniestro
        IdFacturaSiniestro = AdoConsultas.Recordset.Fields("IDFACTURA")
        AxView.Visualizar "Visualizador", IDOC.ImagenObjeto("VOL_SINIESTROS", AdoConsultas.Recordset.Fields("IDFACTURA"), 1)
        TabFacturas.Tab = 1
    End If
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
    Aux = Rs.Fields("NIF") & ""
    TxtNif = Aux
    Aux = Rs.Fields("FECHA") & ""
    TxtFecFac = Aux
    Aux = Rs.Fields("NUM_AUTORIZACION") & ""
    TxtFacAutorizacion = Aux
    Aux = Rs.Fields("NUM_FACTURA") & ""
    TxtFacNumero = Aux
    Aux = Rs.Fields("BASE") & ""
    TxtFacBase = Aux
    Aux = Rs.Fields("TOTAL") & ""
    TxtFacTotal = Aux
    Aux = Rs.Fields("IVA") & ""
    ObjHerramientas.SubBuscaConValor CmbIva, CStr(Aux)
    Aux = Rs.Fields("IMPORTE_IVA") & ""
    TxtFacIva = Aux
    Aux = Rs.Fields("DESCRIPCION") & ""
    TxtFacDescripcion = Aux
    Rs.Close
    Set Rs = Nothing
    CargaGrdMantenimiento AdoConsultas.Recordset.Fields("IDFACTURA")
    
End Sub

Private Sub CmdVols_Click()
Dim Vols As scnVolumenesIDOC.scnVolumenes
   Set Vols = New scnVolumenesIDOC.scnVolumenes
   Vols.vCadenaConexion = Cn.ConnectionString
 '  Vols.ConectarBD

   
   Vols.GestionVolumenes "Modal"
End Sub


Private Sub Dir1_Click()
   On Error Resume Next
   'File1.Path = Dir1.Path
   'CargaFicheros

End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)

'Con F12 guardamos y pasamos a la siguiente *******************************
If KeyCode = 123 Then
        If TabFacturas.TabEnabled(0) = True Then
         'Estamos en Matenimiento, aceptamos e iniciamos un alta
         CmdManAceptar_Click
         If CmdManAlta.Enabled Then CmdManAlta_Click
        Else
         'Estamos en Siniestro, aceptamos e iniciamos un alta
         CmdSinAceptar_Click
         If CmdSinAlta.Enabled Then CmdSinAlta_Click
        End If
    End If
    
'Con F9 guardamos las lineas de detalle *************************************
    If KeyCode = 120 Then
        If TabFacturas.TabEnabled(0) = True Then
         'Estamos en Matenimiento, aceptamos la linea de detalle
         CmdDetAceptar_Click
        Else
         'Estamos en Matenimiento, aceptamos la linea de detalle
         CmdDetSinAceptar_Click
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

Private Sub Form_Load()
 Dim CadCon         As String
    
    'Abrimos la conexión
    CadCon = "Provider=SQLOLEDB.1;Persist Security Info=False;User ID=sa;Initial Catalog=FacturasALD;Data Source=(local)"
    'CadCon = "Provider=SQLOLEDB.1;Persist Security Info=False;User ID=sa;Initial Catalog=FacturasALD;Data Source=SRVPROD"
    Set Cn = New ADODB.Connection
    Cn.Open CadCon
    'Inicializamos el objeto de Herramientas
    Set ObjHerramientas = New Herramientas.ClsHerramientas
    ObjHerramientas.PrpCn = Cn.ConnectionString
    
    'Cargamos las imágenes del interfaz
    CmdManAlta.Picture = Img16.ListImages("Alta").Picture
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
    'Cargamos el CmbIva y por defecto mostramos el 16%
    CmbIva.AddItem "4", 0
    CmbIva.AddItem "7", 1
    CmbIva.AddItem "16", 2
    CmbIva.ListIndex = 2
    
    'Cargamos el CmbSinIva y por defecto mostramos el 16%
    CmbSinIva.AddItem "4", 0
    CmbSinIva.AddItem "7", 1
    CmbSinIva.AddItem "16", 2
    CmbSinIva.ListIndex = 2
    
    '*** Cargamos el AxIdoc ****
    IDOC.CadenaConexion = CadCon
    IDOC.CargarVolumenes
    
    'Inicializamos la variable "VerOrigen" a True pq por defecto se muestra
    VerOrigen = True
    
    GrdFicheros.FetchRowStyle = True
    
    'Iniciamos en Modo Reposo
    ModoReposoMantenimiento
    
    'Cargamos los orifgenes de los Grids
    AdoMantenimiento.ConnectionString = CadCon
    AdoConsultas.ConnectionString = CadCon
    AdoSiniestros.ConnectionString = CadCon
    
    'Establecemos forma de los Grid
    GrdMantenimiento.Columns(0).Width = 720
    GrdMantenimiento.Columns(1).Width = 620
    GrdMantenimiento.Columns(2).Width = 2100
    GrdMantenimiento.Columns(3).Width = 720
    
    GrdSiniestro.Columns(0).Width = 700
    GrdSiniestro.Columns(1).Width = 700
    GrdSiniestro.Columns(2).Width = 500
    GrdSiniestro.Columns(3).Width = 700
    GrdSiniestro.Columns(4).Width = 500
    GrdSiniestro.Columns(5).Width = 700
    GrdSiniestro.Columns(6).Width = 700
    GrdSiniestro.Columns(7).Width = 700
    GrdSiniestro.Columns(8).Width = 700
    GrdSiniestro.Columns(9).Width = 700
    
    'Establecemos dimensiones del Grid de Consultas
    GrdConsultas.Columns(0).Width = 1100
    GrdConsultas.Columns(1).Width = 1100
    GrdConsultas.Columns(2).Width = 1100
    GrdConsultas.Columns(3).Width = 1100
    
    'Inicalizamos los identificadores de Facturas
    IdFacturaMantenimiento = -1
    IdFacturaSiniestro = -1
    CargaFicheros
    HabilitaSiniestro False
End Sub

Private Sub Dir1_Change()
   On Error Resume Next
   File1.Path = Dir1.Path
   CargaFicheros
End Sub
Private Sub CargaFicheros()
 Dim Camino             As String
 Dim Sql                As String
 Dim Rsficheros         As ADODB.Recordset
 Dim Rs                 As ADODB.Recordset
 Dim ListIndex          As Double
 Dim i                  As Integer
 Dim j As Integer
 Dim h As String
   'On Error Resume Next
       
   '1.- Si la ruta es nueva la registramos
    Sql = "SELECT * FROM RUTAS WHERE RUTA='" & File1.Path & "'"
    Set Rsficheros = New ADODB.Recordset
    Set Rs = New ADODB.Recordset
    Rsficheros.Open Sql, Cn, adOpenStatic, adLockReadOnly
    If Rsficheros.EOF Then
        RegistraFicheros
    Else
        IdRuta = Rsficheros!IdRuta
    End If
    Cn.Execute "DELETE FROM AUXILIAR"
    For i = 0 To File1.ListCount - 1
        h = "I"
        Rs.Open "SELECT * FROM FICHEROS WHERE IDRUTA=" & IdRuta & " AND LISTINDEX=" & i, Cn, 3, 1
        If Not Rs.EOF Then
            h = Rs!ESTADO
        End If
        Rs.Close
        Sql = "INSERT INTO AUXILIAR (IDRUTA,LISTINDEX,ESTADO,ELIGE,NOMBRE) VALUES (" & IdRuta & "," & i & ",'" & h & "',0,'" & File1.List(i) & "')"
        Cn.Execute Sql, j
    Next i
    AdoFicheros.ConnectionString = Cn.ConnectionString
    AdoFicheros.RecordSource = "SELECT * FROM AUXILIAR ORDER BY NOMBRE"
    AdoFicheros.Refresh
End Sub
Private Sub Drive1_Change()
   On Error Resume Next
   Dir1.Path = Drive1.Drive
   
End Sub

Private Sub File1_Click()
 Dim Camino             As String
 Dim Sql                As String
 Dim Rsficheros         As ADODB.Recordset
 Dim ListIndex          As Double
 
   'On Error Resume Next
   
   If UCase(Right(File1.FileName, 3)) <> "TIF" Then
        'Si no es TIF nos vamos
        MsgBox "Los ficheros a tratar deben ser TIF, seleccione una carpeta con este tipo de Ficheros", vbInformation, "Ficheros no válidos"
        Exit Sub
   End If
   Camino = File1.Path
   If Right(Camino, 1) <> "\" Then Camino = Camino & "\"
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
        Camino = Camino & File1.FileName
        AxView.Visualizar "Visualizador", Camino
    Else
        'No quedan Ficheros a Tratar en la Carpeta
        MsgBox "Todos los ficheros de esta carpeta han sido o estan siendo tratados y no queda ninguno por tratar", vbInformation, "No quedan Ficheros a tratar"
    End If
    
End Sub

Private Sub IndexarFactura()
'*** Vamos a Indexar la factura en su volumen correspondiente ***
Dim Ruta                As String
Dim Rs As ADODB.Recordset
Dim Rs2 As New ADODB.Recordset
Dim BO As Variant
    If Not AdoFicheros.Recordset.EOF Then
        Set Rs = AdoFicheros.Recordset.Clone
        Rs.Filter = "ELIGE<>0"
        If Rs.RecordCount > 0 Then
            Do Until Rs.EOF
                Ruta = Dir1.Path
                If Right(Ruta, 1) <> "\" Then Ruta = Ruta & "\"
                Ruta = Ruta & Rs("nombre")
                Select Case TabFacturas.Tab
                    Case 0
                        'Indexar Factura de Mantenimiento
                        IDOC.IndexarIDOC "VOL_MANTENIMIENTOS", IdFacturaMantenimiento, IDOC.IdVOlumenIDOC("VOL_MANTENIMIENTOS"), Ruta, "", ""
                    Case 1
                        'Indexar Factura de Siniestro
                        IDOC.IndexarIDOC "VOL_SINIESTROS", IdFacturaSiniestro, IDOC.IdVOlumenIDOC("VOL_SINIESTROS"), Ruta, "", ""
                End Select
                Cn.Execute "update auxiliar set estado='T' where nombre='" & Rs!nombre & "'"
                Rs2.Open "select * from auxiliar where  nombre='" & Rs!nombre & "'", Cn, 3, 1
                If Not Rs2.EOF Then
                    Cn.Execute "update ficheros set estado='T' where idruta=" & Rs2!IdRuta & " and listindex=" & Rs2!ListIndex
                End If
                Rs2.Close
                Rs.MoveNext
            Loop
            Cn.Execute "update auxiliar set elige=0"
        Else
            Ruta = Dir1.Path
            If Right(Ruta, 1) <> "\" Then Ruta = Ruta & "\"
            Ruta = Ruta & AdoFicheros.Recordset.Fields("nombre")
            Select Case TabFacturas.Tab
                Case 0
                    'Indexar Factura de Mantenimiento
                    IDOC.IndexarIDOC "VOL_MANTENIMIENTOS", IdFacturaMantenimiento, IDOC.IdVOlumenIDOC("VOL_MANTENIMIENTOS"), Ruta, "", ""
                Case 1
                    'Indexar Factura de Siniestro
                    IDOC.IndexarIDOC "VOL_SINIESTROS", IdFacturaSiniestro, IDOC.IdVOlumenIDOC("VOL_SINIESTROS"), Ruta, "", ""
            End Select
                Cn.Execute "update auxiliar set estado='T' where nombre='" & AdoFicheros.Recordset.Fields("nombre") & "'"
                Rs2.Open "select * from auxiliar where  nombre='" & AdoFicheros.Recordset.Fields("nombre") & "'", Cn, 3, 1
                If Not Rs2.EOF Then
                    Cn.Execute "update ficheros set estado='T' where idruta=" & Rs2!IdRuta & " and listindex=" & Rs2!ListIndex
                End If
                Rs2.Close
        End If
        Rs.Close
        Set Rs = Nothing
        BO = AdoFicheros.Recordset.Bookmark
        AdoFicheros.Refresh
        AdoFicheros.Recordset.Bookmark = BO + 1
    End If
End Sub

Private Sub IndexarFacturaMod()
'*** Vamos a Indexar la factura en su volumen correspondiente ***
Dim Ruta                As String
Dim Rs As ADODB.Recordset
Dim Rs2 As New ADODB.Recordset
Dim BO As Variant
    If Not AdoFicheros.Recordset.EOF Then
        Set Rs = AdoFicheros.Recordset.Clone
        Rs.Filter = "ELIGE<>0 and ESTADO='I'"
        If Rs.RecordCount > 0 Then
            Do Until Rs.EOF
                Ruta = Dir1.Path
                If Right(Ruta, 1) <> "\" Then Ruta = Ruta & "\"
                Ruta = Ruta & Rs("nombre")
                Select Case TabFacturas.Tab
                    Case 0
                        'Indexar Factura de Mantenimiento
                        IDOC.IndexarIDOC "VOL_MANTENIMIENTOS", IdFacturaMantenimiento, IDOC.IdVOlumenIDOC("VOL_MANTENIMIENTOS"), Ruta, "", ""
                    Case 1
                        'Indexar Factura de Siniestro
                        IDOC.IndexarIDOC "VOL_SINIESTROS", IdFacturaSiniestro, IDOC.IdVOlumenIDOC("VOL_SINIESTROS"), Ruta, "", ""
                End Select
                Cn.Execute "update auxiliar set estado='T' where nombre='" & Rs!nombre & "'"
                Rs2.Open "select * from auxiliar where  nombre='" & Rs!nombre & "'", Cn, 3, 1
                If Not Rs2.EOF Then
                    Cn.Execute "update ficheros set estado='T' where idruta=" & Rs2!IdRuta & " and listindex=" & Rs2!ListIndex
                End If
                Rs2.Close
                Rs.MoveNext
            Loop
            Cn.Execute "update auxiliar set elige=0"
        Else
            If AdoFicheros.Recordset.Fields("ESTADO") = "I" Then
                Ruta = Dir1.Path
                If Right(Ruta, 1) <> "\" Then Ruta = Ruta & "\"
                Ruta = Ruta & AdoFicheros.Recordset.Fields("nombre")
                Select Case TabFacturas.Tab
                    Case 0
                        'Indexar Factura de Mantenimiento
                        IDOC.IndexarIDOC "VOL_MANTENIMIENTOS", IdFacturaMantenimiento, IDOC.IdVOlumenIDOC("VOL_MANTENIMIENTOS"), Ruta, "", ""
                    Case 1
                        'Indexar Factura de Siniestro
                        IDOC.IndexarIDOC "VOL_SINIESTROS", IdFacturaSiniestro, IDOC.IdVOlumenIDOC("VOL_SINIESTROS"), Ruta, "", ""
                End Select
                    Cn.Execute "update auxiliar set estado='T' where nombre='" & AdoFicheros.Recordset.Fields("nombre") & "'"
                    Rs2.Open "select * from auxiliar where  nombre='" & AdoFicheros.Recordset.Fields("nombre") & "'", Cn, 3, 1
                    If Not Rs2.EOF Then
                        Cn.Execute "update ficheros set estado='T' where idruta=" & Rs2!IdRuta & " and listindex=" & Rs2!ListIndex
                    End If
                    Rs2.Close
            ElseIf MsgBox("Desea agregar el archivo " & AdoFicheros.Recordset.Fields("nombre") & "?", vbYesNo) = vbYes Then
                
                Ruta = Dir1.Path
                If Right(Ruta, 1) <> "\" Then Ruta = Ruta & "\"
                Ruta = Ruta & AdoFicheros.Recordset.Fields("nombre")
                Select Case TabFacturas.Tab
                    Case 0
                        'Indexar Factura de Mantenimiento
                        IDOC.IndexarIDOC "VOL_MANTENIMIENTOS", IdFacturaMantenimiento, IDOC.IdVOlumenIDOC("VOL_MANTENIMIENTOS"), Ruta, "", ""
                    Case 1
                        'Indexar Factura de Siniestro
                        IDOC.IndexarIDOC "VOL_SINIESTROS", IdFacturaSiniestro, IDOC.IdVOlumenIDOC("VOL_SINIESTROS"), Ruta, "", ""
                End Select
                    Cn.Execute "update auxiliar set estado='T' where nombre='" & AdoFicheros.Recordset.Fields("nombre") & "'"
                    Rs2.Open "select * from auxiliar where  nombre='" & AdoFicheros.Recordset.Fields("nombre") & "'", Cn, 3, 1
                    If Not Rs2.EOF Then
                        Cn.Execute "update ficheros set estado='T' where idruta=" & Rs2!IdRuta & " and listindex=" & Rs2!ListIndex
                    End If
                    Rs2.Close
            End If
        End If
        Rs.Close
        Set Rs = Nothing
        BO = AdoFicheros.Recordset.Bookmark
        AdoFicheros.Refresh
        AdoFicheros.Recordset.Bookmark = BO + 1
    End If
End Sub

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
 Dim i                   As Double
       
    IdRuta = ObjHerramientas.FunAutoNumerico("RUTAS")
    While IdRuta = -1
        IdRuta = ObjHerramientas.FunAutoNumerico("RUTAS")
    Wend
    
    ' Guardamos la Ruta de la Carpeta a tratar en la tabla Rutas
    Sql = "INSERT INTO RUTAS (IDRUTA,RUTA) VALUES (" & IdRuta & ",'" & File1.Path & "')"
    Cn.Execute Sql
    
    ' Creamos en la tabla Ficheros un registro por cada fichero que tenemos en la ruta
    For i = 0 To File1.ListCount - 1
        Sql = "INSERT INTO FICHEROS (IDRUTA,LISTINDEX,ESTADO) VALUES (" & IdRuta & "," & i & ",'" & "I" & "')"
        Cn.Execute Sql
    Next i
   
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
End Sub

Private Sub LimpiarMantenimiento()
   'Limpiamos la Cabecera
    TxtFecFac = ""
    TxtFacAutorizacion = ""
    TxtFacNumero = ""
    TxtFacBase = ""
    TxtFacTotal = ""
    CmbIva.ListIndex = 2
    TxtFacIva = ""
    TxtFacDescripcion = ""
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
    TxtDetAutorizacion = ""
    TxtDetCodDesglose = ""
    TxtDetDescripcion = ""
    TxtDetBase = ""
 End Sub
Private Sub CargaGrdMantenimiento(Id As Double)
 Dim StrSql             As String
 
    StrSql = "SELECT * FROM DETALLES_MANTENIMIENTO WHERE IDFACTURA=" & Id
    AdoMantenimiento.RecordSource = StrSql
    AdoMantenimiento.Refresh
End Sub

'******************************************************************************************************
'******************************************************************************************************
'*                                  GESTION DE FACTURAS DE SINIESTROS                                 *
'******************************************************************************************************
'******************************************************************************************************

Private Sub ModoEdicionSiniestro()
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
    TxtSinDes = ""
    CmbSinIva.ListIndex = 2
    TxtSinIva = ""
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
End Sub

Private Sub CargaGrdSiniestro(IdSin As Double)
 Dim Sql            As String
 
    Sql = "SELECT * FROM DETALLES_SINIESTRO WHERE IDFACTURA =" & IdSin
    AdoSiniestros.RecordSource = Sql
    AdoSiniestros.Refresh
    
End Sub

Private Sub CmdSinAlta_Click()
'*** Comenzamos el Alta de una Factura de Siniestro ***
    
    IdFacturaSiniestro = ObjHerramientas.FunAutoNumerico("FACTURAS_SINIESTRO")
    If IdFacturaSiniestro = -1 Then
        MsgBox "No se puede iniciar el Alta por concurrencia de Usuarios, inténtelo de nuevo", vbInformation, "No se puede iniciar el Alta"
    Else
        AccionSin = "Alta"
        'Vamos a ver si los ficheros son Tif
        If AdoFicheros.Recordset.RecordCount > 0 Then
            If UCase(Right(AdoFicheros.Recordset.Fields("nombre"), 3)) <> "TIF" Then
            'Si no es TIF nos vamos
            MsgBox "Los ficheros a tratar deben ser TIF, seleccione una carpeta con este tipo de Ficheros", vbInformation, "Ficheros no válidos"
            Exit Sub
            End If
        End If
        TxtSinNif = ""
        FrmEmpresas.PrpTipoFactura = "S"
        FrmEmpresas.Show vbModal
        ModoEdicionSiniestro
        LimpiarSiniestro
        LimpìarDetSiniestro
        TxtSinFec.SetFocus
        CargaGrdSiniestro IdFacturaSiniestro
    End If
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
        BajaSiniestro
        LimpiarSiniestro
        AxView.Visualizar "Navegador", Trim(File1.Path & File1.FileName)
        CmdBuscar_Click
        IdFacturaSiniestro = -1
     End If
    End If
End Sub

Private Sub BajaSiniestro()
'*** Damos de baja la Factura presentada en la pantalla ***
 Dim Sql                As String
    Sql = "DELETE FROM DETALLES_SINIESTRO WHERE IDFACTURA=" & IdFacturaSiniestro
    Cn.Execute Sql
    Sql = "DELETE FROM FACTURAS_SINIESTRO WHERE IDFACTURA=" & IdFacturaSiniestro
    Cn.Execute Sql
    IDOC.BorrarUD "VOL_SINIESTROS", IdFacturaSiniestro, -1, 1
End Sub

Private Sub CmdSinModificar_Click()
    '*** Modificamos una Factura de Siniestro ***
    If IdFacturaSiniestro = -1 Then
        MsgBox "Para modificar una Factura debe tenerla cargada previamente", vbInformation, "No hay ninguna factura cargada"
    Else
        AccionSin = "Modificar"
        ModoEdicionSiniestro
    End If
End Sub

Private Sub CmdSinAceptar_Click()
Dim MensajeCalculo          As String
Select Case AccionSin
        Case "Alta"
            If ObligadosCabeceraSin = "" Then
                If AdoSiniestros.Recordset.RecordCount = 0 Then
                    If MsgBox("La Factura no tiene lineas de detalle, ¿Desea registrarla de todos modos?", vbQuestion + vbYesNo, "Factura sin Detalles") = vbYes Then
                        IndexarFactura
                        AltaSiniestro
                        ModoReposoSiniestro
                        LimpìarDetSiniestro
                        CargaGrdSiniestro -1
                        ModoReposoDetSin
                        IdFacturaSiniestro = -1
                    End If
                Else
                'Comprobamos que tenemos descuentos iguales para las mismo tipo de lineas de detalle
                'Comprobar si hay descuento en cabecera y detalles que esté bien aplicado
                    If Not DescuentosIguales Then
                        MsgBox "No puede haber descuentos diferentes para un mismo tipo de líneas de detalle " & vbNewLine & _
                               "Repase la factura y si ha introducido los valores correctamente Recházela indicando este motivo", vbCritical, "Factura Incorrecta"
                    ElseIf DescuentoCabeceraErroneo Then
                        MsgBox "Al calcular el importe total aplicando el descuento de la cabecera no se corresponde con el introducido " & vbNewLine & _
                               "Repase la factura y si ha introducido los valores correctamente Recházela indicando este motivo", vbCritical, "Factura Incorrecta"
                    ElseIf TxtSinBase <> CalculaTotalSiniestro2 Then
                        MensajeCalculo = "Se debe cumplir la igualdad; Importe Base = [((mano obra * nº horas) - dto) + ((piezas * nº piezas)- dto) + reparacion ] " & vbNewLine & _
                                "y los datos actuales son:" & vbNewLine & _
                                "                   Importe Base = " & TxtSinBase & vbNewLine & _
                                "                   [((mano obra * nº horas) - dto) + ((piezas * nº piezas)- dto) + reparacion ] = " & CalculaTotalSiniestro & vbNewLine & vbNewLine & _
                                "Si la factura esta bien pinche en ACEPTAR y la factura se archivará como correcta, en caso contrario" & vbNewLine & _
                                "                pinche en CANCELAR y podrá rechazarla indicando el motivo"
                                
                         If MsgBox(MensajeCalculo, vbOKCancel + vbCritical, "Factura Incorrecta") = vbOK Then
                                IndexarFactura
                                AltaSiniestro
                                ModoReposoSiniestro
                                LimpiarSiniestro
                                IdFacturaSiniestro = -1
                        End If
                    Else
                        IndexarFactura
                        AltaSiniestro
                        ModoReposoSiniestro
                        LimpiarSiniestro
                        IdFacturaSiniestro = -1
                    End If
                End If
            Else
               MsgBox "No puede dejar en blanco el campo: " & ObligadosCabeceraSin, vbInformation, "Introduzca valor"
            End If
        Case "Modificar"
            If ObligadosCabeceraSin = "" Then
                If AdoSiniestros.Recordset.RecordCount = 0 Then
                    If MsgBox("La Factura no tiene lineas de detalle, ¿Desea registrarla de todos modos?", vbQuestion + vbYesNo, "Factura sin Detalles") = vbYes Then
                        ModificacionSiniestro
                        ModoReposoSiniestro
                        IndexarFacturaMod
                        IdFacturaSiniestro = -1
                    End If
                Else
                        ModificacionSiniestro
                        ModoReposoSiniestro
                        IndexarFacturaMod
                        IdFacturaSiniestro = -1
                End If
            Else
               MsgBox "No puede dejar en blanco el campo: " & ObligadosCabeceraSin, vbInformation, "Introduzca valor"
            End If
    End Select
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
    BaseSumada = Format(CDbl(RsDetalles.Fields("SUMBASE")), "#0.00")
    RsDetalles.Close
    Set RsDetalles = Nothing
    Total = Format(CDbl(TxtSinTot), "#0.00")
    BaseConDescuento = Format(BaseSumada - ((BaseSumada * TxtSinDto) / 100), "#0.00")
    CalculoDelTotal = Format(BaseConDescuento - ((BaseConDescuento * CmbSinIva.List(CmbSinIva.ListIndex)) / 100), "#0.00")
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
        DtoMo = Format(RsDetalles.Fields("DTO_MANO_OBRA"), "#0.00")
        RsDetalles.MoveNext
        While Not RsDetalles.EOF
            If DtoMo <> Format(RsDetalles.Fields("DTO_MANO_OBRA"), "#0.00") Then GoTo Error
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
        DtoPiezas = Format(RsDetalles.Fields("DTO_PIEZAS"), "#0.00")
        RsDetalles.MoveNext
        While Not RsDetalles.EOF
            If DtoPiezas <> Format(RsDetalles.Fields("DTO_PIEZAS"), "#0.00") Then GoTo Error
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
    
    Calculo = Format(Calculo, "#0.00")
    CalculaTotalSiniestro2 = Calculo
End Function

Private Sub CmdSinCancelar_Click()
   Dim Sql                As String
    Select Case AccionMant
        Case "Alta"
               'Hay que eliminar de la BD las lineas de Detalle que pudieran existir
               Sql = "DELETE FROM DETALLES_SINIESTRO WHERE IDFACTURA=" & IdFacturaSiniestro
               Cn.Execute Sql
        Case "Modificacion"
            'Solo limpiamos las cajas y ponemos la siguiente Factura a tratar
    End Select
    File1.ListIndex = DameListIndex(DameIdRuta)
    IdFacturaSiniestro = -1
    LimpiarSiniestro
    LimpìarDetSiniestro
    ModoReposoSiniestro
End Sub

Private Sub CmdDetSinAlta_Click()
'*** Alta de Detalle de Siniestro ***
 
    IdDetalleSiniestro = ObjHerramientas.FunAutoNumerico("DETALLES_SINIESTRO")
    
    If IdDetalleSiniestro = -1 Then
        MsgBox "No puede iniciar el Alta por concurrencia de Usuarios,vuelva a intentarlo", vbInformation, "Inténtelo de Nuevo"
    Else
        ModoEdicionDetSiniestro
        'LimpìarDetSiniestro
        TxtDetSinDto.SetFocus
        AccionDetSin = "Alta"
        LimpìarDetSiniestro
        TxtDetSinAut = TxtSinAut
    End If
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
End Sub

Private Sub CmdDetSinModificar_Click()
   If AdoSiniestros.Recordset.EOF Then
        MsgBox "No hay ningún registro seleccionado para poder ser borrado", vbInformation, "No se puede realizar el borrado"
        Exit Sub
    End If
    ModoEdicionDetSiniestro
    AccionDetSin = "Modificacion"
    TxtDetSinAut.SetFocus
End Sub

Private Sub CmdDetSinAceptar_Click()
    Select Case AccionDetSin
        Case "Alta"
            If ObligatoriosDetSin = "" Then
                IdDetalleSiniestro = ObjHerramientas.FunAutoNumerico("DETALLES_SINIESTRO")
                If IdDetalleSiniestro = -1 Then
                    MsgBox "No se puede realizar el Alta del detalle de Factura por concurrencia de usuarios, inténtelo de nuevo", vbInformation, "Vuelva a intentarlo"
                Else
                    If LineaSiniestroValida Then
                        'El Calculo de linea es válido procedemos a registrar la linea de factura
                        AltaDetSin
                        ModoReposoDetSin
                        CargaGrdSiniestro IdFacturaSiniestro
                        CmdDetSinAlta.SetFocus
                    End If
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
End Sub

Private Function LineaSiniestroValida() As Boolean
On Error GoTo VerError
Dim CalculoLinea            As Double
Dim TipoLinea               As String
'Devolvemos True si la linea es válida, en caso contrario mostramos mensaje y devolvemos False
    'Si no tenemos Importe Base de linea nos vamos
    If TxtDetSinBase = "" = True Then
        MsgBox "No ha introducido el valor del Importe Base de la linea de detalle", vbExclamation, "Introduzca Importe Base de linea"
        LineaSiniestroValida = False
        Exit Function
    End If
    'Tenemos que ver de que tipo es la linea
    If TxtDetSinPie.Text <> "" And Val(TxtDetSinPie.Text) <> 0 Then
        'La linea es de Piezas
        TipoLinea = "Piezas"
        If TxtDetSinDtoPie <> "" And Val(TxtDetSinDtoPie) <> 0 Then
            'La linea tiene descuento
            CalculoLinea = TxtDetSinPie.Text - (TxtDetSinPie.Text * TxtDetSinDtoPie) / 100
        Else
            CalculoLinea = TxtDetSinPie
        End If
        CalculoLinea = CalculoLinea * CDbl(TxtDetSinNum)
    ElseIf TxtDetSinMan <> "" And TxtDetSinMan <> 0 Then
        'La linea es de Mano de Obra
        TipoLinea = "Mano de Obra"
        If TxtDetSinDtoMan <> "" And TxtDetSinDtoMan <> 0 Then
            'La linea tiene descuento
            CalculoLinea = TxtDetSinMan - ((TxtDetSinMan * TxtDetSinDtoMan) / 100)
        Else
            CalculoLinea = TxtDetSinMan
        End If
        CalculoLinea = CalculoLinea * TxtDetSinHor
    ElseIf TxtDetSinRep <> "" Then
        'La linea es de Reparación
        TipoLinea = "Reparacion"
        CalculoLinea = TxtDetSinRep
    End If
    'Formateamos el cálculo de línea con 2 decimales
    CalculoLinea = Format(CalculoLinea, "#0.00")
    If Format(TxtDetSinBase, "#0.00") = CalculoLinea Then
        LineaSiniestroValida = True
    Else
        If MsgBox("La Linea corresponde al concepto: " & TipoLinea & vbNewLine & vbNewLine & _
        "El cálculo da como resultado: " & CalculoLinea & vbNewLine & "El importe base es de: " & TxtDetSinBase & vbNewLine & vbNewLine & _
        "Si pincha en Aceptar se aceptará la linea tal y como está, si pincha en Cancelar podrá modificarla", vbOKCancel + vbExclamation, "Revise la linea de detalle") = vbOK Then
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
    If TxtSinNif.Text = "" Then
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
 
    Descripcion = TxtSinDes
    If Descripcion = "" Then Descripcion = "Factura de Siniestro"
    If TxtSinDto = "" Then TxtSinDto = 0
    ObjHerramientas.SubCambiarCaracter FrmFacturas, "'", "´"
    Sql = "UPDATE FACTURAS_SINIESTRO SET " & _
          "NUM_AUTORIZACION='" & TxtSinAut & "'," & _
          "FECHA='" & TxtSinFec & "'," & _
          "NUM_FACTURA='" & TxtSinNum & "'," & _
          "DESCRIPCION='" & Descripcion & "'," & _
          "DTO=" & Replace(TxtSinDto, ",", ".") & "," & _
          "IVA=" & CmbSinIva.List(CmbSinIva.ListIndex) & "," & _
          "BASE=" & Replace(TxtSinBase, ",", ".") & "," & _
          "IMPORTE_IVA=" & Replace(TxtSinIva, ",", ".") & "," & _
          "NIF='" & TxtSinNif & "'," & _
          "TOTAL=" & Replace(TxtSinTot, ",", ".") & _
          " WHERE IDFACTURA=" & IdFacturaSiniestro
    Cn.Execute Sql
    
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
    
    Sql = "INSERT INTO DETALLES_SINIESTRO (IDDETALLE,IDFACTURA,NUM_AUTORIZACION,COD_DESGLOSE,DESCRIPCION," & _
          "DTO,BASE,HORAS,MANO_OBRA,DTO_MANO_OBRA,PIEZAS,DTO_PIEZAS,REPARACION,NUM_PIEZAS) VALUES (" & _
          IdDetalleSiniestro & _
          "," & IdFacturaSiniestro & ",'" & _
          TxtDetSinAut & "',7335,'Siniestro'," & _
          Replace(TxtDetSinDto, ",", ".") & "," & Replace(TxtDetSinBase, ",", ".") & "," & _
          Replace(TxtDetSinHor, ",", ".") & "," & Replace(TxtDetSinMan, ",", ".") & "," & _
          Replace(TxtDetSinDtoMan, ",", ".") & "," & Replace(TxtDetSinPie, ",", ".") & "," & _
          Replace(TxtDetSinDtoPie, ",", ".") & "," & Replace(TxtDetSinRep, ",", ".") & "," & _
          Replace(TxtDetSinNum, ",", ".") & ")"
          
    Cn.Execute Sql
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
End Sub

Private Sub AltaSiniestro()
'*** Registamos una Factura de Siniestro en la Base de Datos ***
 Dim Sql            As String
 Dim Descripcion    As String
 Dim IdNif          As Double
 
        Descripcion = TxtSinDes
        If Descripcion = "" Then Descripcion = "Factura de Siniestro"
        If TxtSinDto = "" Then TxtSinDto = 0
        ObjHerramientas.SubCambiarCaracter FrmFacturas, "'", "´"
       
        Sql = "INSERT INTO FACTURAS_SINIESTRO (IDFACTURA,NUM_AUTORIZACION,FECHA,NUM_FACTURA," & _
              "DESCRIPCION,IVA,BASE,DTO,IMPORTE_IVA,TOTAL,RECHAZADA,NIF) VALUES (" & _
              IdFacturaSiniestro & ",'" & TxtSinAut & "','" & TxtSinFec & "','" & _
              TxtSinNum & "','" & Descripcion & "'," & CmbSinIva.List(CmbSinIva.ListIndex) & _
              "," & Replace(TxtSinBase, ",", ".") & "," & Replace(TxtSinDto, ",", ".") & "," & Replace(TxtSinIva, ",", ".") & "," & Replace(TxtSinTot, ",", ".") & ",'N','" & _
              TxtSinNif & "')"
        Cn.Execute Sql
    'Marcamos esta Factura como Terminada ("T")
    IdRuta = DameIdRuta
    Sql = "UPDATE FICHEROS SET ESTADO='T' WHERE IDRUTA=" & IdRuta & " AND LISTINDEX=" & File1.ListIndex
    Cn.Execute Sql
    'Pasamos a la siguiente
    File1.ListIndex = DameListIndex(DameIdRuta)
    If File1.ListIndex = -1 Then
        'No quedan Ficheros a Tratar en la Carpeta
        MsgBox "Todos los ficheros de esta carpeta han sido o estan siendo tratados y no queda ninguno por tratar", vbInformation, "No quedan Ficheros a tratar"
    End If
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
    Aux = Rs.Fields("DTO") & ""
    TxtSinDto = Aux
    Aux = Rs.Fields("DESCRIPCION") & ""
    TxtSinDes = Aux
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

Private Sub Form_Unload(Cancel As Integer)
    On Error Resume Next
     If Terminar Then
        Unload Me
     Else
        If MsgBox("¿Desea salir de la aplicación?", vbQuestion + vbYesNo, "Confirmación de término de sesión") = vbYes Then
            Cn.Close
            Set Cn = Nothing
            Set ObjHerramientas = Nothing
            Unload Me
        Else
            Cancel = -1
        End If
     End If
    Set ObjHerramientas = Nothing
End Sub

Private Sub GrdConsultas_DblClick()
    CmdVerConsulta_Click
End Sub

Private Sub GrdFicheros_FetchRowStyle(ByVal Split As Integer, Bookmark As Variant, ByVal RowStyle As TrueOleDBGrid80.StyleDisp)
Dim Rs As ADODB.Recordset

    Set Rs = AdoFicheros.Recordset.Clone
    Rs.Bookmark = Bookmark
    Select Case Rs!ESTADO
        Case "I"
            RowStyle = GrdFicheros.Styles("Normal")
        Case "T"
            RowStyle = GrdFicheros.Styles("EnAzul")
        Case "R"
            RowStyle = GrdFicheros.Styles("EnRojo")
    End Select
End Sub

Private Sub GrdFicheros_LostFocus()
    AdoFicheros.Recordset.Update
End Sub

Private Sub TabFacturas_Click(PreviousTab As Integer)
 Dim Sql            As String
 Dim IdNif          As Double
 
   Select Case TabFacturas.Tab
    Case 2
        CmdBuscar_Click
        TxtConNif.SetFocus
   End Select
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
            ValorLinea = CDbl(Rs.Fields("MANO_OBRA") * Rs.Fields("HORAS")) - CDbl((Rs.Fields("MANO_OBRA")) * DtoMo)
            Mo = Mo + ValorLinea
        Else
            Mo = Mo + CDbl(Rs.Fields("MANO_OBRA") * Rs.Fields("HORAS"))
        End If
        Mo = Format(Mo, "#0.00")
        'Acumulamos el importe de las Piezas
        DtoPiezas = Rs.Fields("DTO_PIEZAS")
        If DtoPiezas <> 0 Then
            DtoPiezas = DtoPiezas / 100
            ValorLinea = CDbl(Rs.Fields("PIEZAS") * Rs.Fields("NUM_PIEZAS")) - (CDbl(Rs.Fields("PIEZAS")) * DtoPiezas)
            Piezas = Piezas + ValorLinea
        Else
            Piezas = Piezas + CDbl(Rs.Fields("PIEZAS") * Val(Rs.Fields("NUM_PIEZAS") & ""))
        End If
        Piezas = Format(Piezas, "#0.00")
        'Acumulamos el importe de Reparación
        Reparacion = Reparacion + CDbl(Rs.Fields("REPARACION"))
        Reparacion = Format(Reparacion, "#0.00")
        Rs.MoveNext
    Wend
    Rs.Close
    Set Rs = Nothing
    Resultado = Mo + Piezas + Reparacion
    Resultado = Format(Resultado, "#0.00")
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
 Dim Iva            As Integer
    '1.- Guardamos la Cabecera de Factura con el campo rechazada='S'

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
        
        Sql = "INSERT INTO FACTURAS_MANTENIMIENTO (IDFACTURA,NUM_AUTORIZACION,FECHA,NUM_FACTURA," & _
              "DESCRIPCION,IVA,BASE,DTO,IMPORTE_IVA,TOTAL,RECHAZADA,NIF) VALUES (" & _
              IdFacturaMantenimiento & ",'" & TxtFacAutorizacion & "','" & TxtFecFac & "','" & _
              TxtFacNumero & "','" & Descripcion & "'," & Iva & _
              "," & Replace(TxtFacBase, ",", ".") & "," & Dto & "," & Replace(TxtFacIva, ",", ".") & "," & _
              Replace(TxtFacTotal, ",", ".") & ",'S','" & TxtNif & "')"
        
        Cn.Execute Sql
    '2.- Creamos el registro correspondiente en la tabla "FACTURAS_RECHAZADAS"
        Sql = "INSERT INTO FACTURAS_RECHAZADAS (IDFACTURA,TIPO,IDMOTIVO) VALUES (" & _
            IdFacturaMantenimiento & ",'MANTENIMIENTO'," & IdMotivo & ")"
            Cn.Execute Sql
    '3.- Marcamos la factura como "R" en "FICHEROS"
        IdRuta = DameIdRuta
        Sql = "UPDATE FICHEROS SET ESTADO='R' WHERE IDRUTA=" & IdRuta & " AND LISTINDEX=" & File1.ListIndex
        Cn.Execute Sql
    '4.- Pasamos al siguiente del File1
    File1.ListIndex = DameListIndex(DameIdRuta)
    If File1.ListIndex = -1 Then
        'No quedan Ficheros a Tratar en la Carpeta
        MsgBox "Todos los ficheros de esta carpeta han sido o estan siendo tratados y no queda ninguno por tratar", vbInformation, "No quedan Ficheros a tratar"
    End If
    '5.- Ponemos la variable Id a -1
    IdFacturaMantenimiento = -1
End Sub

Public Sub ApartarSiniestro(IdMotivo As Long)

 Dim Sql            As String
 Dim Descripcion    As String
 Dim Nif            As String
 Dim Iva            As Integer
    '1.- Guardamos la Cabecera de Factura con el campo rechazada='S'
  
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
        
        ObjHerramientas.SubCambiarCaracter FrmFacturas, "'", "´"
       
        Sql = "INSERT INTO FACTURAS_SINIESTRO (IDFACTURA,NUM_AUTORIZACION,FECHA,NUM_FACTURA," & _
              "DESCRIPCION,IVA,BASE,DTO,IMPORTE_IVA,TOTAL,RECHAZADA,NIF) VALUES (" & _
              IdFacturaSiniestro & ",'" & TxtSinAut & "','" & TxtSinFec & "','" & _
              TxtSinNum & "','" & Descripcion & "'," & Iva & _
              "," & Replace(TxtSinBase, ",", ".") & "," & Replace(TxtSinDto, ",", ".") & "," & Replace(TxtSinIva, ",", ".") & "," & Replace(TxtSinTot, ",", ".") & _
              ",'S','" & TxtSinNif & "')"
        
        Cn.Execute Sql
    '2.- Creamos el registro correspondiente en la tabla "FACTURAS_RECHAZADAS"
      Sql = "INSERT INTO FACTURAS_RECHAZADAS (IDFACTURA,TIPO,IDMOTIVO) VALUES (" & _
            IdFacturaSiniestro & ",'SINIESTRO'," & IdMotivo & ")"
            Cn.Execute Sql
    '3.- Marcamos la factura como "R" en "FICHEROS"
        IdRuta = DameIdRuta
        Sql = "UPDATE FICHEROS SET ESTADO='R' WHERE IDRUTA=" & IdRuta & " AND LISTINDEX=" & File1.ListIndex
        Cn.Execute Sql
    '4.- Pasamos al siguiente del File1
        File1.ListIndex = DameListIndex(DameIdRuta)
        If File1.ListIndex = -1 Then
            'No quedan Ficheros a Tratar en la Carpeta
            MsgBox "Todos los ficheros de esta carpeta han sido o estan siendo tratados y no queda ninguno por tratar", vbInformation, "No quedan Ficheros a tratar"
        End If
    '5.- Ponemos la variable Id a -1
     IdFacturaSiniestro = -1
End Sub

Private Sub TxtConNif_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then CmdBuscar_Click
End Sub

Private Sub TxtConNum_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then CmdBuscar_Click
End Sub

Private Sub TxtDetBase_GotFocus()
    SeleccionarTxt TxtDetBase
End Sub

Private Sub TxtDetSinBase_GotFocus()
    SeleccionarTxt TxtDetSinBase
End Sub

Private Sub TxtDetSinBase_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        SendKeys Chr(9)
    End If
End Sub

Private Sub TxtDetSinBase_LostFocus()
    TxtForm TxtDetSinBase
End Sub

Private Sub TxtDetSinDto_GotFocus()
    SeleccionarTxt TxtDetSinDto
End Sub

Private Sub TxtDetSinDto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        SendKeys Chr(9)
    End If
End Sub

Private Sub TxtDetSinDto_LostFocus()
    TxtForm TxtDetSinDto
End Sub


Private Sub TxtDetSinDtoMan_GotFocus()
     SeleccionarTxt TxtDetSinDtoMan
End Sub
Private Sub TxtDetSinDtoMan_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        SendKeys Chr(9)
    End If
End Sub

Private Sub TxtDetSinDtoMan_LostFocus()
    TxtForm TxtDetSinDtoMan
End Sub

Private Sub TxtDetSinDtoPie_GotFocus()
    SeleccionarTxt TxtDetSinDtoPie
End Sub

Private Sub TxtDetSinDtoPie_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        SendKeys Chr(9)
    End If
End Sub

Private Sub TxtDetSinDtoPie_LostFocus()
    TxtForm TxtDetSinDtoPie
End Sub

Private Sub TxtDetSinHor_GotFocus()
    SeleccionarTxt TxtDetSinHor
End Sub
Private Sub TxtDetSinHor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        SendKeys Chr(9)
    End If
End Sub

Private Sub TxtDetSinHor_LostFocus()
    TxtForm TxtDetSinHor
End Sub

Private Sub TxtDetSinMan_GotFocus()
    SeleccionarTxt TxtDetSinMan
End Sub

Private Sub TxtDetSinMan_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        SendKeys Chr(9)
    End If
End Sub

Private Sub TxtDetSinMan_LostFocus()
    TxtForm TxtDetSinMan
End Sub

Private Sub TxtDetSinNum_GotFocus()
    SeleccionarTxt TxtDetSinNum
End Sub
Private Sub TxtDetSinNum_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        SendKeys Chr(9)
    End If
End Sub

Private Sub TxtDetSinNum_LostFocus()
    TxtForm TxtDetSinNum
End Sub


Private Sub TxtDetSinPie_GotFocus()
    SeleccionarTxt TxtDetSinPie
End Sub
Private Sub TxtDetSinPie_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        SendKeys Chr(9)
    End If
End Sub

Private Sub TxtDetSinPie_LostFocus()
    TxtForm TxtDetSinPie
End Sub

Private Sub TxtDetSinRep_GotFocus()
    SeleccionarTxt TxtDetSinRep
End Sub

Private Sub TxtDetSinRep_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        SendKeys Chr(9)
    End If
End Sub

Private Sub TxtDetSinRep_LostFocus()
    TxtForm TxtDetSinRep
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
    txt.Text = Format(Val(Replace(txt.Text, ",", ".")), "#0.00")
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
    TxtForm TxtFacBase
End Sub

Private Sub TxtFacDescripcion_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then SendKeys Chr(9)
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
End Sub
Private Sub TxtFaciva_GotFocus()
    SeleccionarTxt TxtFacIva
End Sub

Private Sub TxtFaciva_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        SendKeys Chr(9)
    End If
End Sub

Private Sub TxtFaciva_LostFocus()
    TxtForm TxtFacIva
End Sub
Private Sub TxtFacAutorizacion_GotFocus()
    SeleccionarTxt TxtFacAutorizacion
End Sub

Private Sub TxtFacAutorizacion_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        SendKeys Chr(9)
    End If
End Sub
Private Sub TxtFacNumero_GotFocus()
    SeleccionarTxt TxtFacNumero
End Sub

Private Sub TxtFacNumero_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        SendKeys Chr(9)
    End If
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

Private Sub TxtSinBase_GotFocus()
    SeleccionarTxt TxtSinBase
End Sub

Private Sub TxtSinBase_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        SendKeys Chr(9)
    End If
End Sub

Private Sub TxtSinBase_LostFocus()
    TxtForm TxtSinBase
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

Private Sub TxtSinIva_GotFocus()
    SeleccionarTxt TxtSinIva
End Sub

Private Sub TxtSinIva_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        SendKeys Chr(9)
    End If
End Sub

Private Sub TxtSinIva_LostFocus()
    TxtForm TxtSinIva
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
End Sub

