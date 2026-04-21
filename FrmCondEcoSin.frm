VERSION 5.00
Object = "{562E3E04-2C31-4ECE-83F4-4017EEE51D40}#8.0#0"; "todg8.ocx"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Begin VB.Form FrmCondEcoSin 
   Caption         =   "Condiciones Económicas"
   ClientHeight    =   5085
   ClientLeft      =   405
   ClientTop       =   6165
   ClientWidth     =   17025
   LinkTopic       =   "Form1"
   ScaleHeight     =   5085
   ScaleWidth      =   17025
   Begin VB.CheckBox Check1 
      Caption         =   "Año en curso"
      Height          =   255
      Left            =   14640
      TabIndex        =   12
      Top             =   0
      Value           =   1  'Checked
      Width           =   2055
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   330
      Left            =   13320
      Top             =   4920
      Visible         =   0   'False
      Width           =   4605
      _ExtentX        =   8123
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
   Begin VB.CommandButton CmdSalir 
      Caption         =   "Salir"
      Height          =   330
      Left            =   15000
      TabIndex        =   0
      Top             =   4320
      Width           =   1680
   End
   Begin TrueOleDBGrid80.TDBGrid TDBGrid1 
      Bindings        =   "FrmCondEcoSin.frx":0000
      Height          =   3795
      Left            =   0
      TabIndex        =   1
      Top             =   240
      Width           =   17025
      _ExtentX        =   30030
      _ExtentY        =   6694
      _LayoutType     =   4
      _RowHeight      =   -2147483647
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "CIF"
      Columns(0).DataField=   "CIF"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "TALLER"
      Columns(1).DataField=   "TALLER"
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "M.O. CARRO"
      Columns(2).DataField=   "MANOOBRACARR"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "FECHA M.O"
      Columns(3).DataField=   "FECHA_MANOOBRACARR"
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "DTO M-O."
      Columns(4).DataField=   "DES_MANOOBRACARR"
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "FECHA DTO M.O."
      Columns(5).DataField=   "FECHA_DESCMANOOBRACARR"
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).Caption=   "DTO. MAT. CARR"
      Columns(6).DataField=   "DES_MATERIALCARR"
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   0
      Columns(7)._MaxComboItems=   5
      Columns(7).Caption=   "FECHA DTO MAT."
      Columns(7).DataField=   "FECHA_DESMATERIALCARR"
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(8)._VlistStyle=   0
      Columns(8)._MaxComboItems=   5
      Columns(8).Caption=   "MARCA"
      Columns(8).DataField=   "MARCA"
      Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(9)._VlistStyle=   0
      Columns(9)._MaxComboItems=   5
      Columns(9).Caption=   "PROVINCIA"
      Columns(9).DataField=   "PROVINCIA"
      Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(10)._VlistStyle=   0
      Columns(10)._MaxComboItems=   5
      Columns(10).Caption=   "POBLACION"
      Columns(10).DataField=   "POBLACION"
      Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(11)._VlistStyle=   0
      Columns(11)._MaxComboItems=   5
      Columns(11).Caption=   "DIRECCION"
      Columns(11).DataField=   "DIRECCION"
      Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(12)._VlistStyle=   0
      Columns(12)._MaxComboItems=   5
      Columns(12).Caption=   "TELEFONO"
      Columns(12).DataField=   "TELEFONO"
      Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   13
      Splits(0)._UserFlags=   0
      Splits(0).RecordSelectorWidth=   503
      Splits(0)._SavedRecordSelectors=   -1  'True
      Splits(0)._GSX_SAVERECORDSELECTORS=   0
      Splits(0).DividerColor=   13160660
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=13"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=2037"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1958"
      Splits(0)._ColumnProps(4)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(5)=   "Column(1).Width=3889"
      Splits(0)._ColumnProps(6)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(7)=   "Column(1)._WidthInPix=3810"
      Splits(0)._ColumnProps(8)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(9)=   "Column(2).Width=1826"
      Splits(0)._ColumnProps(10)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(11)=   "Column(2)._WidthInPix=1746"
      Splits(0)._ColumnProps(12)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(13)=   "Column(3).Width=1773"
      Splits(0)._ColumnProps(14)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(15)=   "Column(3)._WidthInPix=1693"
      Splits(0)._ColumnProps(16)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(17)=   "Column(4).Width=1429"
      Splits(0)._ColumnProps(18)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(19)=   "Column(4)._WidthInPix=1349"
      Splits(0)._ColumnProps(20)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(21)=   "Column(5).Width=1667"
      Splits(0)._ColumnProps(22)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(23)=   "Column(5)._WidthInPix=1588"
      Splits(0)._ColumnProps(24)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(25)=   "Column(6).Width=1614"
      Splits(0)._ColumnProps(26)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(27)=   "Column(6)._WidthInPix=1535"
      Splits(0)._ColumnProps(28)=   "Column(6).Order=7"
      Splits(0)._ColumnProps(29)=   "Column(7).Width=1720"
      Splits(0)._ColumnProps(30)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(31)=   "Column(7)._WidthInPix=1640"
      Splits(0)._ColumnProps(32)=   "Column(7).Order=8"
      Splits(0)._ColumnProps(33)=   "Column(8).Width=2434"
      Splits(0)._ColumnProps(34)=   "Column(8).DividerColor=0"
      Splits(0)._ColumnProps(35)=   "Column(8)._WidthInPix=2355"
      Splits(0)._ColumnProps(36)=   "Column(8).Order=9"
      Splits(0)._ColumnProps(37)=   "Column(9).Width=2090"
      Splits(0)._ColumnProps(38)=   "Column(9).DividerColor=0"
      Splits(0)._ColumnProps(39)=   "Column(9)._WidthInPix=2011"
      Splits(0)._ColumnProps(40)=   "Column(9).Order=10"
      Splits(0)._ColumnProps(41)=   "Column(10).Width=2011"
      Splits(0)._ColumnProps(42)=   "Column(10).DividerColor=0"
      Splits(0)._ColumnProps(43)=   "Column(10)._WidthInPix=1931"
      Splits(0)._ColumnProps(44)=   "Column(10).Order=11"
      Splits(0)._ColumnProps(45)=   "Column(11).Width=4048"
      Splits(0)._ColumnProps(46)=   "Column(11).DividerColor=0"
      Splits(0)._ColumnProps(47)=   "Column(11)._WidthInPix=3969"
      Splits(0)._ColumnProps(48)=   "Column(11).Order=12"
      Splits(0)._ColumnProps(49)=   "Column(12).Width=1667"
      Splits(0)._ColumnProps(50)=   "Column(12).DividerColor=0"
      Splits(0)._ColumnProps(51)=   "Column(12)._WidthInPix=1588"
      Splits(0)._ColumnProps(52)=   "Column(12).Order=13"
      Splits.Count    =   1
      PrintInfos(0)._StateFlags=   0
      PrintInfos(0).Name=   "piInternal 0"
      PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=Arial"
      PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=Arial"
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
      _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=114,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
      _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(7)   =   ":id=1,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(8)   =   ":id=1,.fontname=Myriad Pro"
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
      _StyleDefs(44)  =   "Splits(0).Columns(3).Style:id=50,.parent=13"
      _StyleDefs(45)  =   "Splits(0).Columns(3).HeadingStyle:id=47,.parent=14"
      _StyleDefs(46)  =   "Splits(0).Columns(3).FooterStyle:id=48,.parent=15"
      _StyleDefs(47)  =   "Splits(0).Columns(3).EditorStyle:id=49,.parent=17"
      _StyleDefs(48)  =   "Splits(0).Columns(4).Style:id=54,.parent=13"
      _StyleDefs(49)  =   "Splits(0).Columns(4).HeadingStyle:id=51,.parent=14"
      _StyleDefs(50)  =   "Splits(0).Columns(4).FooterStyle:id=52,.parent=15"
      _StyleDefs(51)  =   "Splits(0).Columns(4).EditorStyle:id=53,.parent=17"
      _StyleDefs(52)  =   "Splits(0).Columns(5).Style:id=58,.parent=13"
      _StyleDefs(53)  =   "Splits(0).Columns(5).HeadingStyle:id=55,.parent=14"
      _StyleDefs(54)  =   "Splits(0).Columns(5).FooterStyle:id=56,.parent=15"
      _StyleDefs(55)  =   "Splits(0).Columns(5).EditorStyle:id=57,.parent=17"
      _StyleDefs(56)  =   "Splits(0).Columns(6).Style:id=62,.parent=13"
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
      _StyleDefs(72)  =   "Splits(0).Columns(10).Style:id=78,.parent=13"
      _StyleDefs(73)  =   "Splits(0).Columns(10).HeadingStyle:id=75,.parent=14"
      _StyleDefs(74)  =   "Splits(0).Columns(10).FooterStyle:id=76,.parent=15"
      _StyleDefs(75)  =   "Splits(0).Columns(10).EditorStyle:id=77,.parent=17"
      _StyleDefs(76)  =   "Splits(0).Columns(11).Style:id=82,.parent=13"
      _StyleDefs(77)  =   "Splits(0).Columns(11).HeadingStyle:id=79,.parent=14"
      _StyleDefs(78)  =   "Splits(0).Columns(11).FooterStyle:id=80,.parent=15"
      _StyleDefs(79)  =   "Splits(0).Columns(11).EditorStyle:id=81,.parent=17"
      _StyleDefs(80)  =   "Splits(0).Columns(12).Style:id=86,.parent=13"
      _StyleDefs(81)  =   "Splits(0).Columns(12).HeadingStyle:id=83,.parent=14"
      _StyleDefs(82)  =   "Splits(0).Columns(12).FooterStyle:id=84,.parent=15"
      _StyleDefs(83)  =   "Splits(0).Columns(12).EditorStyle:id=85,.parent=17"
      _StyleDefs(84)  =   "Named:id=33:Normal"
      _StyleDefs(85)  =   ":id=33,.parent=0"
      _StyleDefs(86)  =   "Named:id=34:Heading"
      _StyleDefs(87)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(88)  =   ":id=34,.wraptext=-1"
      _StyleDefs(89)  =   "Named:id=35:Footing"
      _StyleDefs(90)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(91)  =   "Named:id=36:Selected"
      _StyleDefs(92)  =   ":id=36,.parent=33,.bgcolor=&HB7CEFF&,.fgcolor=&H80000001&"
      _StyleDefs(93)  =   "Named:id=37:Caption"
      _StyleDefs(94)  =   ":id=37,.parent=34,.alignment=0,.bgcolor=&HBBFFBB&"
      _StyleDefs(95)  =   "Named:id=38:HighlightRow"
      _StyleDefs(96)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(97)  =   "Named:id=39:EvenRow"
      _StyleDefs(98)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(99)  =   "Named:id=40:OddRow"
      _StyleDefs(100) =   ":id=40,.parent=33"
      _StyleDefs(101) =   "Named:id=41:RecordSelector"
      _StyleDefs(102) =   ":id=41,.parent=34"
      _StyleDefs(103) =   "Named:id=42:FilterBar"
      _StyleDefs(104) =   ":id=42,.parent=33"
      _StyleDefs(105) =   "Named:id=87:2009"
      _StyleDefs(106) =   ":id=87,.parent=33,.bgcolor=&HB7FFFF&"
      _StyleDefs(107) =   "Named:id=88:MTT02008"
      _StyleDefs(108) =   ":id=88,.parent=33,.bgcolor=&HAEC9FF&"
      _StyleDefs(109) =   "Named:id=89:MTT02009"
      _StyleDefs(110) =   ":id=89,.parent=88,.bgcolor=&HBBFFBB&"
      _StyleDefs(111) =   "Named:id=90:MTT02010"
      _StyleDefs(112) =   ":id=90,.parent=89,.bgcolor=&HFB9BA5&"
      _StyleDefs(113) =   "Named:id=91:STT02010"
      _StyleDefs(114) =   ":id=91,.parent=89,.bgcolor=&HDA96FE&"
      _StyleDefs(115) =   "Named:id=92:stt2011"
      _StyleDefs(116) =   ":id=92,.parent=91,.bgcolor=&H80FF&"
      _StyleDefs(117) =   "Named:id=93:mtt2011"
      _StyleDefs(118) =   ":id=93,.parent=91,.bgcolor=&HFC005&,.fgcolor=&H80000007&"
      _StyleDefs(119) =   "Named:id=94:mtt2012"
      _StyleDefs(120) =   ":id=94,.parent=93,.bgcolor=&HA00000&,.fgcolor=&H80000004&"
      _StyleDefs(121) =   "Named:id=95:stt2012"
      _StyleDefs(122) =   ":id=95,.parent=94,.bgcolor=&H2838C4&"
      _StyleDefs(123) =   "Named:id=96:mtt2013"
      _StyleDefs(124) =   ":id=96,.parent=94,.bgcolor=&H0&"
      _StyleDefs(125) =   "Named:id=97:stt2013"
      _StyleDefs(126) =   ":id=97,.parent=94,.bgcolor=&HA030A0&"
      _StyleDefs(127) =   "Named:id=98:mtt2014"
      _StyleDefs(128) =   ":id=98,.parent=97,.bgcolor=&H396A97&"
      _StyleDefs(129) =   "Named:id=99:stt2014"
      _StyleDefs(130) =   ":id=99,.parent=98,.bgcolor=&HB3CBE1&,.fgcolor=&H80000007&"
      _StyleDefs(131) =   "Named:id=100:mtt2015"
      _StyleDefs(132) =   ":id=100,.parent=98,.bgcolor=&H808080&,.fgcolor=&HFFFF&"
      _StyleDefs(133) =   "Named:id=101:stt2015"
      _StyleDefs(134) =   ":id=101,.parent=100,.bgcolor=&HFFFF&,.fgcolor=&HFF0000&"
      _StyleDefs(135) =   "Named:id=102:mtt2016"
      _StyleDefs(136) =   ":id=102,.parent=101,.bgcolor=&H858758&,.fgcolor=&HFFFF&"
      _StyleDefs(137) =   "Named:id=103:stt2016"
      _StyleDefs(138) =   ":id=103,.parent=101,.bgcolor=&H60A0FF&"
      _StyleDefs(139) =   "Named:id=104:mtt2017"
      _StyleDefs(140) =   ":id=104,.parent=102,.bgcolor=&HFF00FF&,.fgcolor=&HFFFFFF&"
      _StyleDefs(141) =   "Named:id=105:stt2017"
      _StyleDefs(142) =   ":id=105,.parent=104,.bgcolor=&HFF00&,.fgcolor=&H800000&"
      _StyleDefs(143) =   "Named:id=106:mtt2018"
      _StyleDefs(144) =   ":id=106,.parent=105,.bgcolor=&H8080FF&,.fgcolor=&H646464&"
      _StyleDefs(145) =   "Named:id=107:stt2018"
      _StyleDefs(146) =   ":id=107,.parent=106,.bgcolor=&HC0FFC0&,.fgcolor=&HFF&"
      _StyleDefs(147) =   "Named:id=108:stt2020"
      _StyleDefs(148) =   ":id=108,.parent=107,.bgcolor=&H80&,.fgcolor=&HFF00FF&"
      _StyleDefs(149) =   "Named:id=109:mtt2020"
      _StyleDefs(150) =   ":id=109,.parent=106,.bgcolor=&HFF0000&,.fgcolor=&HFFFF&"
      _StyleDefs(151) =   "Named:id=110:stt2021"
      _StyleDefs(152) =   ":id=110,.parent=108,.bgcolor=&HFF0000&,.fgcolor=&HFFFF00&,.borderColor=&HC0C0&"
      _StyleDefs(153) =   "Named:id=111:mtt2021"
      _StyleDefs(154) =   ":id=111,.parent=108,.bgcolor=&HFFFF00&"
      _StyleDefs(155) =   "Named:id=112:stt2019"
      _StyleDefs(156) =   ":id=112,.parent=106,.bgcolor=&HC080FF&"
      _StyleDefs(157) =   "Named:id=113:mtt2019"
      _StyleDefs(158) =   ":id=113,.parent=112,.bgcolor=&HC08080&"
      _StyleDefs(159) =   "Named:id=114:stt2022"
      _StyleDefs(160) =   ":id=114,.parent=33,.bgcolor=&HC0C0&"
      _StyleDefs(161) =   "Named:id=115:mtt2022"
      _StyleDefs(162) =   ":id=115,.parent=114,.fgcolor=&H8000FF&"
      _StyleDefs(163) =   "Named:id=116:stt2023"
      _StyleDefs(164) =   ":id=116,.parent=33,.bgcolor=&H8080FF&"
      _StyleDefs(165) =   "Named:id=117:mtt2023"
      _StyleDefs(166) =   ":id=117,.parent=116,.bgcolor=&H808000&,.fgcolor=&HFFFFFF&"
   End
   Begin VB.Label Label6 
      BackColor       =   &H00808000&
      Caption         =   "Mtto 2023"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Index           =   14
      Left            =   12000
      TabIndex        =   34
      Top             =   4600
      Width           =   1275
   End
   Begin VB.Label Label6 
      BackColor       =   &H008080FF&
      Caption         =   "Siniestros 2023"
      ForeColor       =   &H00000000&
      Height          =   240
      Index           =   13
      Left            =   10680
      TabIndex        =   33
      Top             =   4600
      Width           =   1275
   End
   Begin VB.Label Label6 
      BackColor       =   &H0000C0C0&
      Caption         =   "Siniestros 2022"
      ForeColor       =   &H00000000&
      Height          =   240
      Index           =   12
      Left            =   8040
      TabIndex        =   32
      Top             =   4600
      Width           =   1275
   End
   Begin VB.Label Label6 
      BackColor       =   &H0000C0C0&
      Caption         =   "Mtto 2022"
      ForeColor       =   &H00FF00FF&
      Height          =   240
      Index           =   11
      Left            =   9360
      TabIndex        =   31
      Top             =   4600
      Width           =   1275
   End
   Begin VB.Label Label6 
      BackColor       =   &H00FFFF80&
      Caption         =   "Mtto 2021"
      ForeColor       =   &H00FF00FF&
      Height          =   240
      Index           =   10
      Left            =   6720
      TabIndex        =   30
      Top             =   4600
      Width           =   1275
   End
   Begin VB.Label Label6 
      BackColor       =   &H00FF0000&
      Caption         =   "Siniestros 2021"
      ForeColor       =   &H00FFFF00&
      Height          =   240
      Index           =   9
      Left            =   5400
      TabIndex        =   29
      Top             =   4600
      Width           =   1275
   End
   Begin VB.Label Label5 
      BackColor       =   &H00FF0000&
      Caption         =   "Mtto 2020"
      ForeColor       =   &H0000FFFF&
      Height          =   240
      Index           =   12
      Left            =   4080
      TabIndex        =   28
      Top             =   4600
      Width           =   1275
   End
   Begin VB.Label Label6 
      BackColor       =   &H00000080&
      Caption         =   "Siniestros 2020"
      ForeColor       =   &H00FF00FF&
      Height          =   240
      Index           =   8
      Left            =   2760
      TabIndex        =   27
      Top             =   4600
      Width           =   1275
   End
   Begin VB.Label Label5 
      BackColor       =   &H00FFC0C0&
      Caption         =   "Mtto 2019"
      Height          =   240
      Index           =   11
      Left            =   1440
      TabIndex        =   26
      Top             =   4605
      Width           =   1275
   End
   Begin VB.Label Label6 
      BackColor       =   &H00DFAFFF&
      Caption         =   "Siniestros 2019"
      Height          =   240
      Index           =   7
      Left            =   120
      TabIndex        =   25
      Top             =   4600
      Width           =   1275
   End
   Begin VB.Label Label5 
      BackColor       =   &H008080FF&
      Caption         =   "Mtto 2018"
      ForeColor       =   &H00000000&
      Height          =   240
      Index           =   10
      Left            =   12000
      TabIndex        =   24
      Top             =   4320
      Width           =   1275
   End
   Begin VB.Label Label5 
      BackColor       =   &H00C0FFC0&
      Caption         =   "Siniestros 2018"
      ForeColor       =   &H000000FF&
      Height          =   240
      Index           =   9
      Left            =   10680
      TabIndex        =   23
      Top             =   4320
      Width           =   1275
   End
   Begin VB.Label Label5 
      BackColor       =   &H0000FF00&
      Caption         =   "Siniestros 2017"
      ForeColor       =   &H00000000&
      Height          =   240
      Index           =   8
      Left            =   8040
      TabIndex        =   22
      Top             =   4320
      Width           =   1275
   End
   Begin VB.Label Label5 
      BackColor       =   &H00FF00FF&
      Caption         =   "Mtto 2017"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Index           =   7
      Left            =   9360
      TabIndex        =   21
      Top             =   4320
      Width           =   1275
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808000&
      Caption         =   "Mtto 2016"
      ForeColor       =   &H0000FFFF&
      Height          =   240
      Index           =   6
      Left            =   6720
      TabIndex        =   20
      Top             =   4320
      Width           =   1275
   End
   Begin VB.Label Label6 
      BackColor       =   &H008FBFFF&
      Caption         =   "Siniestros 2016"
      ForeColor       =   &H00FF0000&
      Height          =   240
      Index           =   6
      Left            =   5400
      TabIndex        =   19
      Top             =   4320
      Width           =   1275
   End
   Begin VB.Label Label6 
      BackColor       =   &H0000FFFF&
      Caption         =   "Siniestros 2015"
      ForeColor       =   &H00FF0000&
      Height          =   240
      Index           =   5
      Left            =   2760
      TabIndex        =   18
      Top             =   4320
      Width           =   1275
   End
   Begin VB.Label Label5 
      BackColor       =   &H00808080&
      Caption         =   "Mtto 2015"
      ForeColor       =   &H0000FFFF&
      Height          =   240
      Index           =   5
      Left            =   4065
      TabIndex        =   17
      Top             =   4320
      Width           =   1275
   End
   Begin VB.Label Label5 
      BackColor       =   &H00396A97&
      Caption         =   "Mtto 2014"
      ForeColor       =   &H8000000E&
      Height          =   240
      Index           =   4
      Left            =   1425
      TabIndex        =   16
      Top             =   4320
      Width           =   1275
   End
   Begin VB.Label Label6 
      BackColor       =   &H00B3CBE1&
      Caption         =   "Siniestros 2014"
      ForeColor       =   &H80000007&
      Height          =   240
      Index           =   4
      Left            =   120
      TabIndex        =   15
      Top             =   4320
      Width           =   1275
   End
   Begin VB.Label Label5 
      BackColor       =   &H00000000&
      Caption         =   "Mtto 2013"
      ForeColor       =   &H8000000E&
      Height          =   240
      Index           =   3
      Left            =   14625
      TabIndex        =   14
      Top             =   4050
      Width           =   1275
   End
   Begin VB.Label Label6 
      BackColor       =   &H00A060A0&
      Caption         =   "Siniestros 2013"
      ForeColor       =   &H8000000E&
      Height          =   240
      Index           =   3
      Left            =   13320
      TabIndex        =   13
      Top             =   4050
      Width           =   1275
   End
   Begin VB.Label Label6 
      BackColor       =   &H000000C0&
      Caption         =   "Siniestros 2012"
      ForeColor       =   &H8000000E&
      Height          =   240
      Index           =   2
      Left            =   10680
      TabIndex        =   11
      Top             =   4050
      Width           =   1275
   End
   Begin VB.Label Label5 
      BackColor       =   &H00C00000&
      Caption         =   "Mtto 2012"
      ForeColor       =   &H8000000E&
      Height          =   240
      Index           =   2
      Left            =   11985
      TabIndex        =   10
      Top             =   4050
      Width           =   1275
   End
   Begin VB.Label Label5 
      BackColor       =   &H0000C000&
      Caption         =   "Mtto 2011"
      Height          =   240
      Index           =   1
      Left            =   9345
      TabIndex        =   9
      Top             =   4050
      Width           =   1275
   End
   Begin VB.Label Label6 
      BackColor       =   &H000080FF&
      Caption         =   "Siniestros 2011"
      Height          =   240
      Index           =   1
      Left            =   8040
      TabIndex        =   8
      Top             =   4050
      Width           =   1275
   End
   Begin VB.Label Label6 
      BackColor       =   &H00DFAFFF&
      Caption         =   "Siniestros 2010"
      Height          =   240
      Index           =   0
      Left            =   5400
      TabIndex        =   7
      Top             =   4050
      Width           =   1275
   End
   Begin VB.Label Label5 
      BackColor       =   &H00FFC0C0&
      Caption         =   "Mtto 2010"
      Height          =   240
      Index           =   0
      Left            =   6705
      TabIndex        =   6
      Top             =   4050
      Width           =   1275
   End
   Begin VB.Label Label4 
      BackColor       =   &H00C0FFFF&
      Caption         =   "Siniestros 2009"
      Height          =   240
      Left            =   4095
      TabIndex        =   5
      Top             =   4050
      Width           =   1275
   End
   Begin VB.Label Label3 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Siniestros 2008"
      Height          =   240
      Left            =   2790
      TabIndex        =   4
      Top             =   4050
      Width           =   1275
   End
   Begin VB.Label Label2 
      BackColor       =   &H00C0FFC0&
      Caption         =   "Mtto 2009"
      Height          =   240
      Left            =   1485
      TabIndex        =   3
      Top             =   4050
      Width           =   1275
   End
   Begin VB.Label Label1 
      BackColor       =   &H00C0E0FF&
      Caption         =   "Mtto 2008"
      Height          =   240
      Left            =   180
      TabIndex        =   2
      Top             =   4050
      Width           =   1275
   End
End
Attribute VB_Name = "FrmCondEcoSin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub filtragrid()
    Sql = "SELECT     CIF, TALLER, MANOOBRACARR, FECHA_MANOOBRACARR, DES_MANOOBRACARR, FECHA_DESCMANOOBRACARR, DES_MATERIALCARR," & _
            " FECHA_DESMATERIALCARR , MARCA,PROVINCIA,POBLACION,DIRECCION,TELEFONO,TIPO" & _
            " FROM         CONDICIONESECONOMICAS_SINIESTROS where cif='" & FrmEmpresas.Nif & "' "
    If Check1.value = 1 Then
       Sql = Sql & " and year(FECHA_MANOOBRACARR)=" & Year(Now)
    End If
    Sql = Sql & " group by CIF, TALLER, MANOOBRACARR, FECHA_MANOOBRACARR, DES_MANOOBRACARR, FECHA_DESCMANOOBRACARR, DES_MATERIALCARR," & _
    " FECHA_DESMATERIALCARR , MARCA,PROVINCIA,POBLACION,DIRECCION,TELEFONO,TIPO order by FECHA_MANOOBRACARR DESC, TALLER "
            
    
    Adodc1.ConnectionString = CadenaConexion
    Adodc1.RecordSource = Sql
    Adodc1.Refresh
    'Adodc1.Recordset.MoveLast
    
    If Adodc1.Recordset.RecordCount = 0 And Check1.value = 1 Then
'    Sql = "SELECT     CIF, TALLER, MANOOBRACARR, FECHA_MANOOBRACARR, DES_MANOOBRACARR, FECHA_DESCMANOOBRACARR, DES_MATERIALCARR," & _
'            " FECHA_DESMATERIALCARR , MARCA,PROVINCIA,POBLACION,DIRECCION,TELEFONO,TIPO" & _
'            " FROM         CONDICIONESECONOMICAS_SINIESTROS where cif='" & FrmEmpresas.Nif & "' "
'       Sql = Sql & " and year(FECHA_MANOOBRACARR)=" & Year(Now) - 1
'    Sql = Sql & " group by CIF, TALLER, MANOOBRACARR, FECHA_MANOOBRACARR, DES_MANOOBRACARR, FECHA_DESCMANOOBRACARR, DES_MATERIALCARR," & _
'    " FECHA_DESMATERIALCARR , MARCA,PROVINCIA,POBLACION,DIRECCION,TELEFONO,TIPO order by FECHA_MANOOBRACARR DESC, TALLER "
'    Adodc1.ConnectionString = cadenaconexion
'    Adodc1.RecordSource = Sql
'    Adodc1.Refresh
'
    Check1.value = 0
    End If
    On Error Resume Next
    Adodc1.Recordset.MoveFirst
End Sub

Private Sub Check1_Click()
    filtragrid
End Sub

Private Sub CmdSalir_Click()
If Adodc1.Recordset.EOF = False Then
    FrmFacturas.FraCondEco.Visible = True
    FrmFacturas.TxtMOCarro.text = Adodc1.Recordset.Fields("MANOOBRACARR")
    FrmFacturas.TxtFechaMO.text = Adodc1.Recordset.Fields("FECHA_MANOOBRACARR")
    FrmFacturas.TxtDtoMO.text = Adodc1.Recordset.Fields("DES_MANOOBRACARR")
    FrmFacturas.TxtFechaDto1.text = Adodc1.Recordset.Fields("FECHA_DESCMANOOBRACARR")
    FrmFacturas.TxtDtoMat.text = Adodc1.Recordset.Fields("DES_MATERIALCARR")
    FrmFacturas.TxtFechaDto2.text = Adodc1.Recordset.Fields("FECHA_DESMATERIALCARR")
    FrmFacturas.TxtMarca.text = Adodc1.Recordset.Fields("MARCA")
    FrmFacturas.FraCondEco.Visible = True
    Unload Me
Else
    Unload Me
End If
End Sub

Private Sub Form_Load()
    Dim Sql As String
    Dim Rs As New ADODB.Recordset
    
    TDBGrid1.FetchRowStyle = True
    
    filtragrid
End Sub

Private Sub TDBGrid1_DblClick()
    FrmFacturas.FraCondEco.Visible = True
    FrmFacturas.TxtMOCarro.text = Adodc1.Recordset.Fields("MANOOBRACARR")
    FrmFacturas.TxtFechaMO.text = Adodc1.Recordset.Fields("FECHA_MANOOBRACARR")
    FrmFacturas.TxtDtoMO.text = Adodc1.Recordset.Fields("DES_MANOOBRACARR")
    FrmFacturas.TxtFechaDto1.text = Adodc1.Recordset.Fields("FECHA_DESCMANOOBRACARR")
    FrmFacturas.TxtDtoMat.text = Adodc1.Recordset.Fields("DES_MATERIALCARR")
    FrmFacturas.TxtFechaDto2.text = Adodc1.Recordset.Fields("FECHA_DESMATERIALCARR")
    FrmFacturas.TxtMarca.text = Adodc1.Recordset.Fields("MARCA")
    FrmFacturas.FraCondEco.Visible = True
    Unload Me
End Sub

Private Sub TDBGrid1_FetchRowStyle(ByVal Split As Integer, bookmark As Variant, ByVal RowStyle As TrueOleDBGrid80.StyleDisp)

    Dim RsStile As ADODB.Recordset
    Set RsStile = Adodc1.Recordset.Clone
    RsStile.bookmark = bookmark
    If Year(RsStile!FECHA_MANOOBRACARR) = "2008" And RsStile!Tipo = "MT" Then
        RowStyle = TDBGrid1.Styles("Selected")
    ElseIf Year(RsStile!FECHA_MANOOBRACARR) = "2009" And RsStile!Tipo = "MT" Then
        RowStyle = TDBGrid1.Styles("Caption")
    ElseIf Year(RsStile!FECHA_MANOOBRACARR) = "2009" And RsStile!Tipo = "ST" Then
        RowStyle = TDBGrid1.Styles("2009")
    ElseIf Year(RsStile!FECHA_MANOOBRACARR) = "2010" And RsStile!Tipo = "MT" Then
        RowStyle = TDBGrid1.Styles("MTT02010")
    ElseIf Year(RsStile!FECHA_MANOOBRACARR) = "2010" And RsStile!Tipo = "ST" Then
        RowStyle = TDBGrid1.Styles("STT02010")
    ElseIf Year(RsStile!FECHA_MANOOBRACARR) = "2011" And RsStile!Tipo = "MT" Then
        RowStyle = TDBGrid1.Styles("MTT2011")
    ElseIf Year(RsStile!FECHA_MANOOBRACARR) = "2011" And RsStile!Tipo = "ST" Then
        RowStyle = TDBGrid1.Styles("STT2011")
    ElseIf Year(RsStile!FECHA_MANOOBRACARR) = "2012" And RsStile!Tipo = "MT" Then
        RowStyle = TDBGrid1.Styles("MTT2012")
    ElseIf Year(RsStile!FECHA_MANOOBRACARR) = "2012" And RsStile!Tipo = "ST" Then
        RowStyle = TDBGrid1.Styles("STT2012")
    ElseIf Year(RsStile!FECHA_MANOOBRACARR) = "2013" And RsStile!Tipo = "MT" Then
        RowStyle = TDBGrid1.Styles("MTT2013")
    ElseIf Year(RsStile!FECHA_MANOOBRACARR) = "2013" And RsStile!Tipo = "ST" Then
        RowStyle = TDBGrid1.Styles("STT2013")
    ElseIf Year(RsStile!FECHA_MANOOBRACARR) = "2014" And RsStile!Tipo = "MT" Then
        RowStyle = TDBGrid1.Styles("MTT2014")
    ElseIf Year(RsStile!FECHA_MANOOBRACARR) = "2014" And RsStile!Tipo = "ST" Then
        RowStyle = TDBGrid1.Styles("STT2014")
    ElseIf Year(RsStile!FECHA_MANOOBRACARR) = "2015" And RsStile!Tipo = "MT" Then
        RowStyle = TDBGrid1.Styles("MTT2015")
    ElseIf Year(RsStile!FECHA_MANOOBRACARR) = "2015" And RsStile!Tipo = "ST" Then
        RowStyle = TDBGrid1.Styles("STT2015")
    ElseIf Year(RsStile!FECHA_MANOOBRACARR) = "2016" And RsStile!Tipo = "MT" Then
        RowStyle = TDBGrid1.Styles("MTT2016")
    ElseIf Year(RsStile!FECHA_MANOOBRACARR) = "2016" And RsStile!Tipo = "ST" Then
        RowStyle = TDBGrid1.Styles("STT2016")
    ElseIf Year(RsStile!FECHA_MANOOBRACARR) = "2017" And RsStile!Tipo = "MT" Then
        RowStyle = TDBGrid1.Styles("MTT2017")
    ElseIf Year(RsStile!FECHA_MANOOBRACARR) = "2017" And RsStile!Tipo = "ST" Then
        RowStyle = TDBGrid1.Styles("STT2017")
    ElseIf Year(RsStile!FECHA_MANOOBRACARR) = "2018" And RsStile!Tipo = "MT" Then
        RowStyle = TDBGrid1.Styles("MTT2018")
    ElseIf Year(RsStile!FECHA_MANOOBRACARR) = "2018" And RsStile!Tipo = "ST" Then
        RowStyle = TDBGrid1.Styles("STT2018")
    ElseIf Year(RsStile!FECHA_MANOOBRACARR) = "2019" And RsStile!Tipo = "MT" Then
        RowStyle = TDBGrid1.Styles("MTT2019")
    ElseIf Year(RsStile!FECHA_MANOOBRACARR) = "2019" And RsStile!Tipo = "ST" Then
        RowStyle = TDBGrid1.Styles("STT2019")
    ElseIf Year(RsStile!FECHA_MANOOBRACARR) = "2020" And RsStile!Tipo = "MT" Then
        RowStyle = TDBGrid1.Styles("MTT2020")
    ElseIf Year(RsStile!FECHA_MANOOBRACARR) = "2020" And RsStile!Tipo = "ST" Then
        RowStyle = TDBGrid1.Styles("STT2020")
    ElseIf Year(RsStile!FECHA_MANOOBRACARR) = "2021" And RsStile!Tipo = "MT" Then
        RowStyle = TDBGrid1.Styles("MTT2021")
    ElseIf Year(RsStile!FECHA_MANOOBRACARR) = "2021" And RsStile!Tipo = "ST" Then
        RowStyle = TDBGrid1.Styles("STT2021")
    ElseIf Year(RsStile!FECHA_MANOOBRACARR) = "2022" And RsStile!Tipo = "MT" Then
        RowStyle = TDBGrid1.Styles("MTT2022")
    ElseIf Year(RsStile!FECHA_MANOOBRACARR) = "2022" And RsStile!Tipo = "ST" Then
        RowStyle = TDBGrid1.Styles("STT2022")
    ElseIf Year(RsStile!FECHA_MANOOBRACARR) = "2023" And RsStile!Tipo = "MT" Then
        RowStyle = TDBGrid1.Styles("MTT2023")
    ElseIf Year(RsStile!FECHA_MANOOBRACARR) = "2023" And RsStile!Tipo = "ST" Then
        RowStyle = TDBGrid1.Styles("STT2023")
    Else
        RowStyle = TDBGrid1.Styles("Normal")
    End If


End Sub


Private Sub TDBGrid1_HeadClick(ByVal ColIndex As Integer)
    Adodc1.Recordset.Sort = TDBGrid1.Columns(ColIndex).DataField
End Sub
