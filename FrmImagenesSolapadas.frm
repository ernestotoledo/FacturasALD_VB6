VERSION 5.00
Object = "{562E3E04-2C31-4ECE-83F4-4017EEE51D40}#8.0#0"; "todg8.ocx"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{FD1D2C84-4E8F-44D5-B4CB-18C9D294828C}#1.17#0"; "AxIDOC.ocx"
Object = "{C290C003-1BC6-46B7-8CA0-341CBA78B6EA}#1.1#0"; "AxView.ocx"
Begin VB.Form FrmImagenesSolapadas 
   Caption         =   "Listado de Imagenes Solapadas"
   ClientHeight    =   9750
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   13125
   LinkTopic       =   "Form1"
   ScaleHeight     =   9750
   ScaleWidth      =   13125
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton CmdSalir 
      Caption         =   "Salir"
      Height          =   600
      Left            =   12195
      Picture         =   "FrmImagenesSolapadas.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   9090
      Width           =   730
   End
   Begin AxIDOC.scnIDOC IDOC 
      Height          =   240
      Left            =   10800
      TabIndex        =   4
      Top             =   9180
      Visible         =   0   'False
      Width           =   1905
      _ExtentX        =   3360
      _ExtentY        =   423
   End
   Begin AxView.scnAxView Visualizador 
      Height          =   6405
      Left            =   7965
      TabIndex        =   2
      Top             =   45
      Width           =   4965
      _ExtentX        =   8758
      _ExtentY        =   11298
   End
   Begin VB.Frame FraFicheros 
      Caption         =   "Datos de la Factura"
      Height          =   2535
      Left            =   0
      TabIndex        =   1
      Top             =   6480
      Width           =   12930
      Begin VB.CommandButton CmdCancelar 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   12375
         Picture         =   "FrmImagenesSolapadas.frx":014A
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   180
         Width           =   300
      End
      Begin VB.CommandButton CmdAceptar 
         Height          =   345
         Left            =   12060
         Picture         =   "FrmImagenesSolapadas.frx":06D4
         Style           =   1  'Graphical
         TabIndex        =   6
         ToolTipText     =   "Aceptar"
         Top             =   180
         Width           =   300
      End
      Begin TrueOleDBGrid80.TDBGrid TDBGrid2 
         Bindings        =   "FrmImagenesSolapadas.frx":081E
         Height          =   1815
         Left            =   135
         TabIndex        =   5
         Top             =   585
         Width           =   12705
         _ExtentX        =   22410
         _ExtentY        =   3201
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   4
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "ELIGE"
         Columns(0).DataField=   "ELIGE"
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "NUM_AUTORIZACION"
         Columns(1).DataField=   "NUM_AUTORIZACION"
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "NUM_FACTURA"
         Columns(2).DataField=   "NUM_FACTURA"
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "FECHA"
         Columns(3).DataField=   "FECHA"
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).Caption=   "MATRICULA"
         Columns(4).DataField=   "MATRICULA"
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   0
         Columns(5)._MaxComboItems=   5
         Columns(5).Caption=   "CLAVE"
         Columns(5).DataField=   "CLAVE"
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   6
         Splits(0)._UserFlags=   0
         Splits(0).RecordSelectorWidth=   688
         Splits(0)._SavedRecordSelectors=   -1  'True
         Splits(0)._GSX_SAVERECORDSELECTORS=   0
         Splits(0).DividerColor=   14215660
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=6"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
         Splits(0)._ColumnProps(4)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(5)=   "Column(1).Width=2725"
         Splits(0)._ColumnProps(6)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(7)=   "Column(1)._WidthInPix=2646"
         Splits(0)._ColumnProps(8)=   "Column(1)._ColStyle=8196"
         Splits(0)._ColumnProps(9)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(10)=   "Column(2).Width=2725"
         Splits(0)._ColumnProps(11)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(12)=   "Column(2)._WidthInPix=2646"
         Splits(0)._ColumnProps(13)=   "Column(2)._ColStyle=8196"
         Splits(0)._ColumnProps(14)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(15)=   "Column(3).Width=2725"
         Splits(0)._ColumnProps(16)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(17)=   "Column(3)._WidthInPix=2646"
         Splits(0)._ColumnProps(18)=   "Column(3)._ColStyle=8196"
         Splits(0)._ColumnProps(19)=   "Column(3).Order=4"
         Splits(0)._ColumnProps(20)=   "Column(4).Width=2725"
         Splits(0)._ColumnProps(21)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(22)=   "Column(4)._WidthInPix=2646"
         Splits(0)._ColumnProps(23)=   "Column(4)._ColStyle=8196"
         Splits(0)._ColumnProps(24)=   "Column(4).Order=5"
         Splits(0)._ColumnProps(25)=   "Column(5).Width=2725"
         Splits(0)._ColumnProps(26)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(27)=   "Column(5)._WidthInPix=2646"
         Splits(0)._ColumnProps(28)=   "Column(5)._ColStyle=8196"
         Splits(0)._ColumnProps(29)=   "Column(5).Order=6"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   0
         PrintInfos(0).Name=   "piInternal 0"
         PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageHeaderHeight=   0
         PrintInfos(0).PageFooterHeight=   0
         PrintInfos.Count=   1
         DefColWidth     =   0
         HeadLines       =   1
         FootLines       =   1
         MultipleLines   =   0
         CellTipsWidth   =   0
         DeadAreaBackColor=   14215660
         RowDividerColor =   14215660
         RowSubDividerColor=   14215660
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
         _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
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
         _StyleDefs(30)  =   "Splits(0).Columns(0).Style:id=28,.parent=13"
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
         _StyleDefs(42)  =   "Splits(0).Columns(3).Style:id=50,.parent=13,.locked=-1"
         _StyleDefs(43)  =   "Splits(0).Columns(3).HeadingStyle:id=47,.parent=14"
         _StyleDefs(44)  =   "Splits(0).Columns(3).FooterStyle:id=48,.parent=15"
         _StyleDefs(45)  =   "Splits(0).Columns(3).EditorStyle:id=49,.parent=17"
         _StyleDefs(46)  =   "Splits(0).Columns(4).Style:id=54,.parent=13,.locked=-1"
         _StyleDefs(47)  =   "Splits(0).Columns(4).HeadingStyle:id=51,.parent=14"
         _StyleDefs(48)  =   "Splits(0).Columns(4).FooterStyle:id=52,.parent=15"
         _StyleDefs(49)  =   "Splits(0).Columns(4).EditorStyle:id=53,.parent=17"
         _StyleDefs(50)  =   "Splits(0).Columns(5).Style:id=58,.parent=13,.locked=-1"
         _StyleDefs(51)  =   "Splits(0).Columns(5).HeadingStyle:id=55,.parent=14"
         _StyleDefs(52)  =   "Splits(0).Columns(5).FooterStyle:id=56,.parent=15"
         _StyleDefs(53)  =   "Splits(0).Columns(5).EditorStyle:id=57,.parent=17"
         _StyleDefs(54)  =   "Named:id=33:Normal"
         _StyleDefs(55)  =   ":id=33,.parent=0"
         _StyleDefs(56)  =   "Named:id=34:Heading"
         _StyleDefs(57)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(58)  =   ":id=34,.wraptext=-1"
         _StyleDefs(59)  =   "Named:id=35:Footing"
         _StyleDefs(60)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(61)  =   "Named:id=36:Selected"
         _StyleDefs(62)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(63)  =   "Named:id=37:Caption"
         _StyleDefs(64)  =   ":id=37,.parent=34,.alignment=2"
         _StyleDefs(65)  =   "Named:id=38:HighlightRow"
         _StyleDefs(66)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(67)  =   "Named:id=39:EvenRow"
         _StyleDefs(68)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
         _StyleDefs(69)  =   "Named:id=40:OddRow"
         _StyleDefs(70)  =   ":id=40,.parent=33"
         _StyleDefs(71)  =   "Named:id=41:RecordSelector"
         _StyleDefs(72)  =   ":id=41,.parent=34"
         _StyleDefs(73)  =   "Named:id=42:FilterBar"
         _StyleDefs(74)  =   ":id=42,.parent=33"
      End
      Begin MSAdodcLib.Adodc Adodc2 
         Height          =   330
         Left            =   9360
         Top             =   1620
         Visible         =   0   'False
         Width           =   3390
         _ExtentX        =   5980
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
         Caption         =   "Adodc2"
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
   End
   Begin VB.Frame FraImagen 
      Caption         =   "Ficheros solapados"
      Height          =   6450
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   7935
      Begin MSAdodcLib.Adodc Adodc1 
         Height          =   330
         Left            =   3960
         Top             =   5175
         Visible         =   0   'False
         Width           =   2400
         _ExtentX        =   4233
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
      Begin TrueOleDBGrid80.TDBGrid TDBGrid1 
         Bindings        =   "FrmImagenesSolapadas.frx":0833
         Height          =   5910
         Left            =   135
         TabIndex        =   3
         Top             =   315
         Width           =   7665
         _ExtentX        =   13520
         _ExtentY        =   10425
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Fichero"
         Columns(0).DataField=   "IDFICHER"
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   1
         Splits(0)._UserFlags=   0
         Splits(0).RecordSelectorWidth=   688
         Splits(0)._SavedRecordSelectors=   -1  'True
         Splits(0)._GSX_SAVERECORDSELECTORS=   0
         Splits(0).DividerColor=   14215660
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=1"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
         Splits(0)._ColumnProps(4)=   "Column(0).Order=1"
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
         DeadAreaBackColor=   14215660
         RowDividerColor =   14215660
         RowSubDividerColor=   14215660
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
         _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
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
         _StyleDefs(30)  =   "Splits(0).Columns(0).Style:id=28,.parent=13"
         _StyleDefs(31)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=14"
         _StyleDefs(32)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=15"
         _StyleDefs(33)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=17"
         _StyleDefs(34)  =   "Named:id=33:Normal"
         _StyleDefs(35)  =   ":id=33,.parent=0"
         _StyleDefs(36)  =   "Named:id=34:Heading"
         _StyleDefs(37)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(38)  =   ":id=34,.wraptext=-1"
         _StyleDefs(39)  =   "Named:id=35:Footing"
         _StyleDefs(40)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(41)  =   "Named:id=36:Selected"
         _StyleDefs(42)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(43)  =   "Named:id=37:Caption"
         _StyleDefs(44)  =   ":id=37,.parent=34,.alignment=2"
         _StyleDefs(45)  =   "Named:id=38:HighlightRow"
         _StyleDefs(46)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(47)  =   "Named:id=39:EvenRow"
         _StyleDefs(48)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
         _StyleDefs(49)  =   "Named:id=40:OddRow"
         _StyleDefs(50)  =   ":id=40,.parent=33"
         _StyleDefs(51)  =   "Named:id=41:RecordSelector"
         _StyleDefs(52)  =   ":id=41,.parent=34"
         _StyleDefs(53)  =   "Named:id=42:FilterBar"
         _StyleDefs(54)  =   ":id=42,.parent=33"
         _StyleDefs(55)  =   "Named:id=29:Rojo"
         _StyleDefs(56)  =   ":id=29,.parent=39,.bgcolor=&HFF&"
      End
   End
End
Attribute VB_Name = "FrmImagenesSolapadas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Adodc1_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
    Dim Rs As New ADODB.Recordset
    Dim IdFi
    Dim Tabla As String
    Dim Pagina As Double
    Dim Rs2 As New ADODB.Recordset
    If Adodc1.Recordset.RecordCount = 0 Then Exit Sub
    Pagina = CDbl(Adodc1.Recordset.Fields("exten")) + 1
    Tabla = "VOL_MANTENIMIENTOS"
    Rs.Open "select idficha from e_obje00 where idficher='" & Adodc1.Recordset.Fields("idficher") & "' and exten='" & Adodc1.Recordset.Fields("exten") & "'", Cn, 3, 1
        IdFi = Rs!IdFicha
    Rs.Close
        Ima = IDOC.ImagenObjeto(Tabla, IdFi, Pagina)
        If Ima = "" Then
            Tabla = "VOL_SINIESTROS"
            Ima = IDOC.ImagenObjeto(Tabla, IdFi, Pagina)
        End If
        Visualizador.Visualizar "Visualizador", Ima
On Error Resume Next
Cn.Execute "drop table temporal_" & IdUsuActivo
On Error GoTo 0
Sql = "CREATE TABLE [dbo].[TEMPORAL_" & IdUsuActivo & "] (" & _
    " [IDFACTURA] [numeric](18, 0) NOT NULL ," & _
    " [NUM_AUTORIZACION] [varchar] (15) COLLATE Modern_Spanish_CI_AI NULL ," & _
    " [FECHA] [datetime] NULL ," & _
    " [NUM_FACTURA] [varchar] (15) COLLATE Modern_Spanish_CI_AI NULL ," & _
    " [MATRICULA] [varchar] (15) COLLATE Modern_Spanish_CI_AS NULL ," & _
    " [Clave] [varchar] (15) COLLATE Modern_Spanish_CI_AS NULL ," & _
    " [elige] [int] NOT NULL)"

Cn.Execute Sql
Rs.Open "select idficha,IDVOL from e_obje00 where idficher='" & Adodc1.Recordset.Fields("idficher") & "' and exten='" & Adodc1.Recordset.Fields("exten") & "'", Cn, 3, 1
    Do While Not Rs.EOF
        If Rs!idvol = 1 Or Rs!idvol = 4 Then
            Rs2.Open "select * from facturas_mantenimiento where idfactura=" & Rs!IdFicha, Cn, 3, 1
        ElseIf Rs!idvol = 2 Or Rs!idvol = 3 Then
            Rs2.Open "select * from facturas_SINIESTRO where idfactura=" & Rs!IdFicha, Cn, 3, 1
        End If
        If Rs2.RecordCount > 0 Then
            Sql = "INSERT INTO Temporal_" & IdUsuActivo & _
                " (IDFACTURA, NUM_AUTORIZACION, FECHA, NUM_FACTURA,matricula" & _
                " , Clave, elige)" & _
                " VALUES (" & Rs2!IdFactura & ",'" & Rs2!num_autorizacion & "','" & Rs2!Fecha & "','" & Rs2!num_factura & "','" & Rs2!Matricula & "','" & Rs2!Clave & _
                "',0)"
            
            Do While Not Rs2.EOF
                Cn.Execute Sql
                Rs2.MoveNext
            Loop
            Rs2.Close
        End If
        Rs.MoveNext
    Loop
Rs.Close
Sql = "select * from temporal_" & IdUsuActivo
Adodc2.RecordSource = Sql
Adodc2.Refresh
End Sub
Private Sub CmdAceptar_Click()
    Dim Rs As New ADODB.Recordset
    Dim Rs2 As New ADODB.Recordset
    Dim Mensaje As String
    Dim Respuesta As Double
    Adodc2.Recordset.MoveNext
    Adodc2.Recordset.MovePrevious
    Rs.Open "select * from  temporal_" & IdUsuActivo & " where elige=0", Cn, 3, 1
        If Rs.RecordCount = 0 Then
            MsgBox ("No se pueden eliminar todas las asociaciones a la imagen, al menos ha de dejar un registro sin seleccionar")
            Exit Sub
        Else
            Respuesta = MsgBox("Va a  eliminar  las asociaciones a la imagen de las facturas seleccionadas ¿Esta seguro?", vbYesNo)
            If Respuesta = 6 Then
                Mensaje = "Recuerde indexar las correspondientes imagenes"
                Do While Not Rs.EOF
                    Rs2.Open "select * from tif where idfactura=" & Adodc2.Recordset.Fields("idfactura"), Cn, 3, 1
                        If Rs2.RecordCount > 0 Then
                            Mensaje = Mensaje & vbCrLf & Adodc2.Recordset.Fields("NUM_AUTORIZACION") & " .- " & Rs2!RutaOrigen & Rs2!NOMBREFICHERO
                        End If
                        Cn.Execute "delete from e_obje00 where idficha=" & Adodc2.Recordset.Fields("idfactura") & " and idficher='" & Adodc1.Recordset.Fields("idficher") & "' and exten='" & Adodc1.Recordset.Fields("exten") & "'"
                    Rs2.Close
                    Rs.MoveNext
                Loop
            Else
                Rs.Close
                Exit Sub
            End If
        End If
    Rs.Close
    MsgBox (Mensaje)
    Adodc1.Refresh
End Sub

Private Sub CmdCancelar_Click()
    Cn.Execute "update   temporal_" & IdUsuActivo & " set elige=0"
    Adodc2.Refresh
End Sub

Private Sub CmdSalir_Click()
    Unload Me
End Sub

Private Sub Form_Load()
    Dim Sql As String
    Dim Sql2 As String
    
    If FrmHerramientas.TxtConClave.text <> "" Then
        Sql2 = " where idficher in ( select idficher from e_obje00 where idficha in ( select idfactura from " & IIf(FrmHerramientas.OptTipo(0).value, "FACTURAS_MANTENIMIENTO", "FACTURAS_SINIESTRO")
        Sql2 = Sql2 & " where clave='" & FrmHerramientas.TxtConClave.text & "'))"
    Else
        Sql2 = ""
    End If
    IDOC.CadenaConexion = "dsn=FacturasAld;User ID=usuarioscn;pwd=Scn*28860"
    IDOC.CargarTablas
    IDOC.CargarVolumenes
    
    Sql = "SELECT     IDVOL, IDFICHER, EXTEN, COUNT(8) AS Cantidad" & _
            " From E_OBJE00 " & Sql2 & _
            " GROUP BY IDVOL, IDFICHER, EXTEN" & _
            " Having (Count(8) > 1) order by idficher desc"
    
    Adodc2.ConnectionString = CadenaConexion
    Adodc1.ConnectionString = CadenaConexion
    Adodc1.RecordSource = Sql
    Adodc1.Refresh
    'TDBGrid1.FetchRowStyle = True
    
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error Resume Next
Cn.Execute "drop table temporal_" & IdUsuActivo
End Sub

'Private Sub TDBGrid1_FetchRowStyle(ByVal Split As Integer, Bookmark As Variant, ByVal RowStyle As TrueOleDBGrid80.StyleDisp)
'Dim Rs As ADODB.Recordset
'Dim rs2 As New ADODB.Recordset
'Dim Sql As String
'
'    Set Rs = Adodc1.Recordset.Clone
'    Rs.Bookmark = Bookmark
'    Dim tabla As String
'    Select Case Rs!idvol
'        Case 1, 4
'            tabla = "FACTURAS_MANTENIMIENTO"
'        Case 2, 3
'            tabla = "FACTURAS_SINIESTRO"
'    End Select
'    Sql = "select * from " & tabla & " where idfactura in ( select idficha from e_obje00 where idficher='" & Rs!IdFicher & "') and clave='" & FrmHerramientas.TxtConClave.text & "'"
'    rs2.Open Sql, Cn, 3, 1
'
'    If Not rs2.EOF Then
'        RowStyle = TDBGrid1.Styles("Rojo")
'    Else
'        RowStyle = TDBGrid1.Styles("Normal")
'    End If
'    Set Rs = Nothing
'
'End Sub
