VERSION 5.00
Object = "{562E3E04-2C31-4ECE-83F4-4017EEE51D40}#8.0#0"; "todg8.ocx"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Begin VB.Form FrmCodigoDesglose 
   Caption         =   "Códigos de Desglose"
   ClientHeight    =   7575
   ClientLeft      =   255
   ClientTop       =   3525
   ClientWidth     =   6615
   LinkTopic       =   "Form1"
   ScaleHeight     =   7575
   ScaleWidth      =   6615
   Begin VB.TextBox TxtCodigox 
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
      Left            =   1260
      TabIndex        =   3
      Top             =   1200
      Width           =   1275
   End
   Begin VB.Frame Frame3 
      Caption         =   "Nuevo Código de Desglose"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5055
      Left            =   0
      TabIndex        =   18
      Top             =   1800
      Visible         =   0   'False
      Width           =   6600
      Begin VB.TextBox Text2 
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
         Left            =   1260
         TabIndex        =   24
         Top             =   3360
         Width           =   1035
      End
      Begin VB.TextBox Text1 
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
         Left            =   1260
         TabIndex        =   23
         Top             =   2880
         Width           =   1035
      End
      Begin VB.TextBox TxtNueDes3 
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
         Left            =   1260
         TabIndex        =   22
         Top             =   2400
         Width           =   3675
      End
      Begin VB.TextBox TxtNueDes2 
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
         Left            =   1260
         TabIndex        =   21
         Top             =   1920
         Width           =   3675
      End
      Begin VB.TextBox TxtNueDes1 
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
         Left            =   1260
         TabIndex        =   20
         Top             =   1440
         Width           =   3675
      End
      Begin VB.TextBox TxtNueCod 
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
         Left            =   1260
         TabIndex        =   19
         Top             =   960
         Width           =   1035
      End
      Begin VB.CommandButton CmdCancelar 
         Caption         =   "Cancelar"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   600
         Left            =   5700
         Picture         =   "FrmCodigoDesglose.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   27
         Top             =   3840
         Width           =   745
      End
      Begin VB.CommandButton CmdNueAcepta 
         Caption         =   "Aceptar"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   600
         Left            =   4920
         Picture         =   "FrmCodigoDesglose.frx":058A
         Style           =   1  'Graphical
         TabIndex        =   25
         Top             =   3840
         Width           =   745
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "(MA-SI-NE)"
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
         Index           =   9
         Left            =   2640
         TabIndex        =   35
         Top             =   3360
         Width           =   945
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "(0 - 1)"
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
         Index           =   8
         Left            =   2520
         TabIndex        =   34
         Top             =   2880
         Width           =   945
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "KTipo"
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
         Index           =   7
         Left            =   240
         TabIndex        =   33
         Top             =   3390
         Width           =   945
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Tipo"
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
         Index           =   6
         Left            =   240
         TabIndex        =   32
         Top             =   2910
         Width           =   945
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Desglose 3"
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
         Left            =   240
         TabIndex        =   30
         Top             =   2430
         Width           =   945
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Desglose 2"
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
         Left            =   240
         TabIndex        =   29
         Top             =   1950
         Width           =   945
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Desglose 1"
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
         Left            =   240
         TabIndex        =   28
         Top             =   1470
         Width           =   945
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Código"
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
         Left            =   240
         TabIndex        =   26
         Top             =   990
         Width           =   945
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Información de los Desgloses"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5055
      Left            =   0
      TabIndex        =   9
      Top             =   1800
      Width           =   6585
      Begin VB.CommandButton Command2 
         Height          =   340
         Left            =   5880
         Picture         =   "FrmCodigoDesglose.frx":06D4
         Style           =   1  'Graphical
         TabIndex        =   37
         ToolTipText     =   "Modifica un Código de desglose"
         Top             =   960
         Width           =   340
      End
      Begin VB.CommandButton Command1 
         Height          =   340
         Left            =   5880
         Picture         =   "FrmCodigoDesglose.frx":090F
         Style           =   1  'Graphical
         TabIndex        =   36
         ToolTipText     =   "Borra un Código de desglose"
         Top             =   600
         Width           =   340
      End
      Begin VB.CommandButton CmdSinApartar 
         Height          =   340
         Left            =   5880
         Picture         =   "FrmCodigoDesglose.frx":0CFE
         Style           =   1  'Graphical
         TabIndex        =   17
         ToolTipText     =   "Nuevo Código de desglose"
         Top             =   240
         Width           =   340
      End
      Begin MSAdodcLib.Adodc AdoDesgloses 
         Height          =   330
         Left            =   4590
         Top             =   4320
         Visible         =   0   'False
         Width           =   1665
         _ExtentX        =   2937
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
      Begin TrueOleDBGrid80.TDBGrid GrdDesgloses 
         Bindings        =   "FrmCodigoDesglose.frx":1057
         Height          =   3225
         Left            =   60
         TabIndex        =   4
         Top             =   1650
         Width           =   6465
         _ExtentX        =   11404
         _ExtentY        =   5689
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "DESGLOSE 3"
         Columns(0).DataField=   "DESGLOSE3"
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "DESGLOSE 2"
         Columns(1).DataField=   "DESGLOSE2"
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "DESGLOSE 1"
         Columns(2).DataField=   "DESGLOSE1"
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   3
         Splits(0)._UserFlags=   0
         Splits(0).AllowRowSizing=   0   'False
         Splits(0).RecordSelectorWidth=   503
         Splits(0)._SavedRecordSelectors=   -1  'True
         Splits(0)._GSX_SAVERECORDSELECTORS=   0
         Splits(0).DividerColor=   13160660
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=3"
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
         _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=220,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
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
         _StyleDefs(42)  =   "Named:id=33:Normal"
         _StyleDefs(43)  =   ":id=33,.parent=0"
         _StyleDefs(44)  =   "Named:id=34:Heading"
         _StyleDefs(45)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(46)  =   ":id=34,.wraptext=-1"
         _StyleDefs(47)  =   "Named:id=35:Footing"
         _StyleDefs(48)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(49)  =   "Named:id=36:Selected"
         _StyleDefs(50)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(51)  =   "Named:id=37:Caption"
         _StyleDefs(52)  =   ":id=37,.parent=34,.alignment=2"
         _StyleDefs(53)  =   "Named:id=38:HighlightRow"
         _StyleDefs(54)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(55)  =   "Named:id=39:EvenRow"
         _StyleDefs(56)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
         _StyleDefs(57)  =   "Named:id=40:OddRow"
         _StyleDefs(58)  =   ":id=40,.parent=33"
         _StyleDefs(59)  =   "Named:id=41:RecordSelector"
         _StyleDefs(60)  =   ":id=41,.parent=34"
         _StyleDefs(61)  =   "Named:id=42:FilterBar"
         _StyleDefs(62)  =   ":id=42,.parent=33"
         _StyleDefs(63)  =   "Named:id=47:Amarillo"
         _StyleDefs(64)  =   ":id=47,.parent=42,.bgcolor=&HE4C4AF&"
      End
      Begin VB.Frame Frame2 
         Caption         =   "Desglose Seleccionado"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1185
         Left            =   390
         TabIndex        =   10
         Top             =   360
         Width           =   5205
         Begin VB.TextBox TxtDescripcion 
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
            Left            =   1140
            Locked          =   -1  'True
            TabIndex        =   14
            TabStop         =   0   'False
            Top             =   690
            Width           =   3855
         End
         Begin VB.TextBox TxtCodigo 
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
            Left            =   1140
            Locked          =   -1  'True
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   300
            Width           =   1485
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            Caption         =   "Descripción"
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
            Left            =   150
            TabIndex        =   12
            Top             =   780
            Width           =   945
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            Caption         =   "Código"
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
            Left            =   390
            TabIndex        =   11
            Top             =   420
            Width           =   675
         End
      End
   End
   Begin VB.ComboBox TxtDes2 
      BackColor       =   &H00C0FFFF&
      Height          =   315
      Left            =   1260
      TabIndex        =   1
      Text            =   "TxtDes2"
      Top             =   470
      Width           =   3675
   End
   Begin VB.ComboBox CmbDesglose1 
      BackColor       =   &H00C0FFFF&
      Height          =   315
      Left            =   1260
      TabIndex        =   2
      Text            =   "CmbDesglose1"
      Top             =   840
      Width           =   3675
   End
   Begin VB.CommandButton CmdBuscar 
      Caption         =   "Buscar"
      Height          =   510
      Left            =   5430
      Picture         =   "FrmCodigoDesglose.frx":1072
      Style           =   1  'Graphical
      TabIndex        =   7
      TabStop         =   0   'False
      ToolTipText     =   "Buscar Desgloses"
      Top             =   180
      Width           =   700
   End
   Begin VB.CommandButton CmdAceptar 
      Caption         =   "Aceptar"
      Height          =   480
      Left            =   5040
      Picture         =   "FrmCodigoDesglose.frx":15FC
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Aceptar"
      Top             =   6990
      Width           =   750
   End
   Begin VB.TextBox TxtDes3 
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
      Left            =   1260
      TabIndex        =   0
      Top             =   120
      Width           =   3675
   End
   Begin VB.CommandButton CamSalir 
      Caption         =   "Cancelar"
      Height          =   480
      Left            =   5850
      Picture         =   "FrmCodigoDesglose.frx":1746
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Cancelar"
      Top             =   6990
      Width           =   750
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Código"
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
      Index           =   5
      Left            =   240
      TabIndex        =   31
      Top             =   1200
      Width           =   945
   End
   Begin VB.Label Label4 
      Alignment       =   1  'Right Justify
      Caption         =   "Desglose 1"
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
      Left            =   240
      TabIndex        =   16
      Top             =   870
      Width           =   945
   End
   Begin VB.Label Label4 
      Alignment       =   1  'Right Justify
      Caption         =   "Desglose 2"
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
      Left            =   240
      TabIndex        =   15
      Top             =   510
      Width           =   945
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Desglose 3"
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
      Left            =   240
      TabIndex        =   8
      Top             =   150
      Width           =   945
   End
End
Attribute VB_Name = "FrmCodigoDesglose"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim accion As String

Private Sub AdoDesgloses_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
 On Error Resume Next
    TxtCodigo = AdoDesgloses.Recordset.Fields("CODIGO")
    TxtDescripcion = AdoDesgloses.Recordset.Fields("DESGLOSE3")
End Sub

Private Sub CamSalir_Click()
    FrmFacturas.CmdDetAceptar.Enabled = False
    FrmFacturas.CmdDetAlta.Enabled = True
    FrmFacturas.CmdDetBaja.Enabled = True
    FrmFacturas.CmdDetCancelar.Enabled = False
    FrmFacturas.CmdDetModificacion.Enabled = True
    FrmFacturas.CmdManAceptar.Enabled = True
    FrmFacturas.CmdManCancelar.Enabled = True
'    FrmFacturas.CmdDetSinAceptar.Enabled = False
'    FrmFacturas.CmdDetSinAlta.Enabled = True
'    FrmFacturas.CmdDetSinBaja.Enabled = True
'    FrmFacturas.CmdDetSinCancelar.Enabled = False
'    FrmFacturas.CmdDetCmdDetSinModificar.Enabled = True
    
    Unload Me
End Sub

Private Sub CmbDesglose1_Click()
        CmdBuscar_Click
End Sub

Private Sub CmbDesglose1_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 40 Or KeyCode = 13 Then
        GrdDesgloses.SetFocus
    Else
        CmdBuscar_Click
    End If
End Sub

Private Sub CmdAceptar_Click()
    If TxtCodigo = "" Then
        MsgBox "Debe seleccionar un Desglose", vbInformation, "Seleccione Desglose"
    Else
        FrmFacturas.TxtDetCodDesglose = TxtCodigo
        FrmFacturas.TxtDetDescripcion = TxtDescripcion
        Unload Me
    End If
End Sub

Private Sub CmdBuscar_Click()
    CargaGrdDesgloses
End Sub

Private Sub CmdCancelar_Click()
    Frame3.Visible = False
End Sub

Private Sub CmdNueAcepta_Click()
Dim Sql           As String
    If accion = "Alta" Then
    
        If ObjHerramientas.FunCampoTextoRepetido(Trim(TxtNueCod), "codigo", "DESGLOSES") = True Then
            If MsgBox("El código de desglose ya existe, ¿Desea darlo de alta igualmente?", vbInformation + vbYesNo, "Nif/Cif existente") = vbYes Then
                GrabaNueCod
            End If
        Else
            GrabaNueCod
        End If
    Else
        ' actualizo un registro en la tabla DESGLOSES
        Sql = "UPDATE DESGLOSES SET DESGLOSE1 = " & "'" & TxtNueDes1 & "'"
        Sql = Sql & ",DESGLOSE2=" & "'" & TxtNueDes2 & "'"
        Sql = Sql & ",DESGLOSE3=" & "'" & TxtNueDes3 & "'"
        Sql = Sql & ",TIPO=" & "'" & Text1 & "'"
        Sql = Sql & ",KTIPO=" & "'" & Text2 & "'"
        Sql = Sql & " ,CODIGO=" & TxtNueCod.text
        Sql = Sql & " WHERE  CODIGO=" & AdoDesgloses.Recordset.Fields("codigo") & " and  DESGLOSE1='" & AdoDesgloses.Recordset.Fields("DESGLOSE1") & "'  and  DESGLOSE2='" & AdoDesgloses.Recordset.Fields("DESGLOSE2") & "'  and  DESGLOSE3='" & AdoDesgloses.Recordset.Fields("DESGLOSE3") & "'"
        Cn.Execute Sql
    End If
End Sub
Private Sub GrabaNueCod()
Dim Sql             As String
    ObjHerramientas.SubCambiarCaracter Me, "'", "´"

    ' Grabo el nuevo registro en la tabla DESGLOSES
    Sql = "INSERT INTO DESGLOSES ("
    Sql = Sql & "DESGLOSE1,"
    Sql = Sql & "DESGLOSE2,"
    Sql = Sql & "DESGLOSE3,"
    Sql = Sql & "CODIGO,TIPO,KTIPO)"
    ' Ahora van los valores
    Sql = Sql & "VALUES ("
    Sql = Sql & "'" & TxtNueDes1 & "'" & ","
    Sql = Sql & "'" & TxtNueDes2 & "'" & ","
    Sql = Sql & "'" & TxtNueDes3 & "'" & ","
    Sql = Sql & TxtNueCod & ",'" & Text1.text & "','" & Text2.text & "')"

    Cn.Execute Sql
    Frame3.Visible = False

End Sub
Private Sub CmdSinApartar_Click()
    accion = "Alta"
    If Not AdoDesgloses.Recordset.EOF Then
        TxtNueCod = AdoDesgloses.Recordset.Fields("CODIGO")
        TxtNueDes1 = AdoDesgloses.Recordset.Fields("DESGLOSE1")
        TxtNueDes2 = AdoDesgloses.Recordset.Fields("DESGLOSE2")
        TxtNueDes3 = AdoDesgloses.Recordset.Fields("DESGLOSE3")
        Text1 = AdoDesgloses.Recordset.Fields("TIPO")
        Text2 = AdoDesgloses.Recordset.Fields("KTIPO")
    Else
        TxtNueCod = ""
        TxtNueDes1 = ""
        TxtNueDes2 = ""
        TxtNueDes3 = ""
        Text1 = ("0")
        Text2 = ("MA")
    End If
    Frame3.Visible = True
    TxtNueCod.SetFocus
End Sub

Private Sub Command1_Click()
    If Not AdoDesgloses.Recordset.EOF Then
        If MsgBox("Desea borrar el código seleccionado?", vbQuestion + vbYesNo) = vbYes Then
            Cn.Execute "delete from desgloses where CODIGO=" & AdoDesgloses.Recordset.Fields("codigo") & " and  DESGLOSE1='" & AdoDesgloses.Recordset.Fields("DESGLOSE1") & "'  and  DESGLOSE2='" & AdoDesgloses.Recordset.Fields("DESGLOSE2") & "'  and  DESGLOSE3='" & AdoDesgloses.Recordset.Fields("DESGLOSE3") & "'"
            AdoDesgloses.Refresh
        End If
    End If
End Sub

Private Sub Command2_Click()
    accion = "Modifica"
    If Not AdoDesgloses.Recordset.EOF Then
        TxtNueCod = AdoDesgloses.Recordset.Fields("CODIGO")
        TxtNueDes1 = AdoDesgloses.Recordset.Fields("DESGLOSE1")
        TxtNueDes2 = AdoDesgloses.Recordset.Fields("DESGLOSE2")
        TxtNueDes3 = AdoDesgloses.Recordset.Fields("DESGLOSE3")
        Text1 = AdoDesgloses.Recordset.Fields("TIPO")
        Text2 = AdoDesgloses.Recordset.Fields("KTIPO")
    Else
        Exit Sub
    End If
    Frame3.Visible = True
    TxtNueCod.SetFocus

End Sub

Private Sub Form_Activate()
    TxtCodigo = ""
    TxtDescripcion = ""
    CargaGrdDesgloses
End Sub

Private Sub Form_Load()
Dim Rs As New ADODB.Recordset
    GrdDesgloses.Columns(0).width = 2500
    GrdDesgloses.Columns(1).width = 2000
    GrdDesgloses.Columns(2).width = 1500
    GrdDesgloses.FetchRowStyle = True
    AdoDesgloses.ConnectionString = CadenaConexion
    Rs.Open "select distinct desglose1 from desgloses", Cn, 3, 1
    CmbDesglose1.Clear
    Do Until Rs.EOF
        CmbDesglose1.AddItem Rs!Desglose1
        Rs.MoveNext
    Loop
    Rs.Close
    Rs.Open "select distinct desglose2 from desgloses", Cn, 3, 1
    TxtDes2.Clear
    Do Until Rs.EOF
        TxtDes2.AddItem Rs!Desglose2
        Rs.MoveNext
    Loop
    Rs.Close
    Set Rs = Nothing
End Sub

Private Sub TxtTexto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then CmdBuscar_Click
End Sub

Private Sub CargaGrdDesgloses()
 Dim Sql             As String
 
    Sql = "SELECT * FROM DESGLOSES WHERE KTIPO='MA' AND DESGLOSE3 LIKE '%" & TxtDes3 & "%'" & " AND DESGLOSE2 LIKE '%" & TxtDes2 & "%'" & " AND DESGLOSE1 LIKE '%" & CmbDesglose1.text & "%'"
    If TxtCodigox.text <> "" Then
        If Len(TxtCodigox.text) < 4 Then
            Sql = Sql & " and CODIGO >=" & left(TxtCodigox.text & "0000", 4) & " AND CODIGO<" & left(TxtCodigox.text + 1 & "0000", 4)
        Else
            Sql = Sql & " and CODIGO =" & TxtCodigox.text
        End If
    End If
    AdoDesgloses.RecordSource = Sql
    AdoDesgloses.Refresh
    
End Sub


Private Sub GrdDesgloses_FetchRowStyle(ByVal Split As Integer, bookmark As Variant, ByVal RowStyle As TrueOleDBGrid80.StyleDisp)
Dim Rs As ADODB.Recordset
    Set Rs = AdoDesgloses.Recordset.Clone
    Rs.bookmark = bookmark
    If Rs!Tipo = "0" Then
        RowStyle = GrdDesgloses.Styles("Normal")
    Else
        RowStyle = GrdDesgloses.Styles("Amarillo")
    End If
    Rs.Close
    Set Rs = Nothing
End Sub

Private Sub GrdDesgloses_KeyUp(KeyCode As Integer, Shift As Integer)
    If Not AdoDesgloses.Recordset.EOF And KeyCode = 13 Then
        CmdAceptar_Click
    End If
End Sub


Private Sub TxtCodigox_KeyUp(KeyCode As Integer, Shift As Integer)
    If KeyCode = 40 Then
        GrdDesgloses.SetFocus
    ElseIf Len(TxtCodigox.text) = 4 And KeyCode = 13 Then
        CmdAceptar_Click
    Else
        CmdBuscar_Click
    End If
End Sub

Private Sub TxtDes2_Click()
        CmdBuscar_Click
End Sub

'Private Sub TxtDes2_KeyPress(KeyAscii As Integer)
'    If KeyAscii = 13 Then CmdBuscar_Click
'End Sub

Private Sub TxtDes2_KeyUp(KeyCode As Integer, Shift As Integer)
    If KeyCode = 40 Then
        GrdDesgloses.SetFocus
    Else
        CmdBuscar_Click
    End If
End Sub

'Private Sub TxtDes3_KeyPress(KeyAscii As Integer)
'    If KeyAscii = 13 Then CmdBuscar_Click
'End Sub

Private Sub TxtDes3_KeyUp(KeyCode As Integer, Shift As Integer)
    If KeyCode = 40 Then
        GrdDesgloses.SetFocus
    Else
        CmdBuscar_Click
    End If
End Sub
