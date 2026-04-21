VERSION 5.00
Object = "{562E3E04-2C31-4ECE-83F4-4017EEE51D40}#8.0#0"; "todg8.ocx"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Begin VB.Form FrmEmpresas 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Empresas y Nifs"
   ClientHeight    =   5460
   ClientLeft      =   60
   ClientTop       =   5580
   ClientWidth     =   7245
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmEmpresas.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5460
   ScaleWidth      =   7245
   Begin VB.CheckBox Check1 
      Caption         =   "Mostrar Condiciones Económicas"
      Height          =   195
      Left            =   2610
      TabIndex        =   16
      Top             =   765
      Width           =   2715
   End
   Begin VB.CommandButton CmdBaja 
      Caption         =   "Baja"
      Height          =   510
      Left            =   6480
      Picture         =   "FrmEmpresas.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   15
      ToolTipText     =   "Baja de Empresa y Nif"
      Top             =   600
      Width           =   705
   End
   Begin VB.CommandButton CmdGuardar 
      Caption         =   "Alta"
      Height          =   510
      Left            =   5700
      Picture         =   "FrmEmpresas.frx":0454
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Alta de Empresa y Nif"
      Top             =   600
      Width           =   705
   End
   Begin VB.CommandButton CmdBuscar 
      Caption         =   "Buscar"
      Height          =   510
      Left            =   6060
      Picture         =   "FrmEmpresas.frx":059E
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Buscar"
      Top             =   30
      Width           =   645
   End
   Begin VB.CommandButton CamSalir 
      Caption         =   "Cancelar"
      Height          =   480
      Left            =   6390
      Picture         =   "FrmEmpresas.frx":0B28
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Cancelar"
      Top             =   4920
      Width           =   750
   End
   Begin VB.TextBox TxtConEmpresa 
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
      Left            =   810
      MaxLength       =   100
      TabIndex        =   1
      Top             =   240
      Width           =   4845
   End
   Begin VB.CommandButton CmdAceptar 
      Caption         =   "Aceptar"
      Height          =   480
      Left            =   5550
      Picture         =   "FrmEmpresas.frx":10B2
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Aceptar "
      Top             =   4920
      Width           =   750
   End
   Begin VB.Frame Frame1 
      Caption         =   "Información de las Empresas"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3675
      Left            =   90
      TabIndex        =   7
      Top             =   1200
      Width           =   7065
      Begin VB.Frame Frame2 
         Caption         =   "Empresa Seleccionada"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1005
         Left            =   180
         TabIndex        =   8
         Top             =   210
         Width           =   6645
         Begin VB.TextBox TxtEmpresa 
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
            Left            =   1170
            Locked          =   -1  'True
            TabIndex        =   10
            Top             =   270
            Width           =   5325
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
            Height          =   315
            Left            =   1170
            Locked          =   -1  'True
            TabIndex        =   9
            Top             =   630
            Width           =   1515
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            Caption         =   "Empresa"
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
            Left            =   330
            TabIndex        =   12
            Top             =   330
            Width           =   795
         End
         Begin VB.Label Label2 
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
            Left            =   510
            TabIndex        =   11
            Top             =   660
            Width           =   615
         End
      End
      Begin MSAdodcLib.Adodc AdoNifs 
         Height          =   330
         Left            =   5100
         Top             =   2880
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
      Begin TrueOleDBGrid80.TDBGrid GrdEmpresas 
         Bindings        =   "FrmEmpresas.frx":11FC
         Height          =   2295
         Left            =   180
         TabIndex        =   2
         Top             =   1260
         Width           =   6645
         _ExtentX        =   11721
         _ExtentY        =   4048
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "EMPRESA"
         Columns(0).DataField=   "EMPRESA"
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "NIF"
         Columns(1).DataField=   "NIF"
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   2
         Splits(0)._UserFlags=   0
         Splits(0).AllowRowSizing=   0   'False
         Splits(0).RecordSelectorWidth=   503
         Splits(0)._SavedRecordSelectors=   -1  'True
         Splits(0)._GSX_SAVERECORDSELECTORS=   0
         Splits(0).DividerColor=   13160660
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=2"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
         Splits(0)._ColumnProps(4)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(5)=   "Column(1).Width=2725"
         Splits(0)._ColumnProps(6)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(7)=   "Column(1)._WidthInPix=2646"
         Splits(0)._ColumnProps(8)=   "Column(1).Order=2"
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
      End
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
      Left            =   810
      TabIndex        =   0
      Top             =   660
      Width           =   1455
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Empresa"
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
      Left            =   60
      TabIndex        =   14
      Top             =   300
      Width           =   705
   End
   Begin VB.Label Label4 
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
      Left            =   120
      TabIndex        =   13
      Top             =   720
      Width           =   645
   End
End
Attribute VB_Name = "FrmEmpresas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'FrmFacturas.Option Explicit
Dim TipoFactura             As String
Public Nif As String

Public Property Let PrpTipoFactura(StrTipoFactura As String)
 'El tipo de Factura será "M" o "S"
    TipoFactura = StrTipoFactura
End Property

Private Sub AdoNifs_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
On Error Resume Next
    TxtEmpresa = AdoNifs.Recordset.Fields("EMPRESA")
    TxtNif = AdoNifs.Recordset.Fields("NIF")
End Sub

Private Sub CamSalir_Click()
    ModoReposoMantenimiento
    ModoReposoSiniestro
    Unload Me
End Sub

Private Sub Check1_Click()
    If Check1.value = 1 Then
        Mostrar = True
    Else
        Mostrar = False
    End If
End Sub

Private Sub CmdAceptar_Click()
    If TxtNif = "" Then
        MsgBox "No ha seleccionado ninguna Empresa", vbInformation, "Seleccione Empresa"
        Exit Sub
    End If
    If FrmFacturas.TabFacturas.Tab = 0 Then
            'El Nif es para una factura de Mantenimiento
            FrmFacturas.TxtNif = TxtNif
            FrmFacturas.TxtNif.Refresh
    ElseIf FrmFacturas.TabFacturas.Tab = 1 Then
            'El Nif es para una factura de Siniestro
            FrmFacturas.TxtSinNif = TxtNif
            FrmFacturas.TxtSinNif.Refresh
    Else
            'El Nif es para Realizar una Consulta
            FrmFacturas.TxtConNif = TxtNif
            FrmFacturas.TxtConNif.Refresh
    End If
    Nif = TxtNif
    StrUltimaEmpresa = TxtEmpresa
    StrUltimaCIF = TxtNif
    If Check1.value = 1 Then
        FrmCondEcoSin.Show 1
    End If
    Unload Me
    
End Sub

Private Sub CmdBaja_Click()
 Dim Sql             As String
    If TxtNif = "" Then
        MsgBox "No tiene ningún Registro seleccionado", vbInformation, "Seleccione Registro"
    Else
        If MsgBox("Desea eliminar la empresa " & TxtEmpresa & " ?", vbYesNo, "Borrar") = vbNo Then Exit Sub
        Sql = "DELETE FROM EMPRESAS WHERE NIF ='" & TxtNif & "' AND EMPRESA ='" & TxtEmpresa & "'"
        Cn.Execute Sql
        CmdBuscar_Click
    End If
End Sub

Private Sub CmdBuscar_Click()
 Dim Sql            As String
 'sql = "SELECT  CIF, TALLER" & _
 " FROM CONDICIONESECONOMICAS_SINIESTROS WHERE taller LIKE '%" & TxtConEmpresa & "%' AND CIF LIKE '%" & TxtConNif & "%'" & _
 " group by  CIF, TALLER order by taller"
    Sql = "SELECT * FROM EMPRESAS WHERE EMPRESA LIKE '%" & TxtConEmpresa & "%' AND NIF LIKE '%" & TxtConNif & "%' ORDER BY EMPRESA"
    AdoNifs.RecordSource = Sql
    AdoNifs.Refresh
End Sub

Private Sub CmdGuardar_Click()
 Dim Sql                As String
 
    If TxtConEmpresa = "" Then
        MsgBox "No puede dejar en blanco el Campo Empresa", vbInformation, "Introduzca valor"
    ElseIf TxtConNif = "" Then
        MsgBox "No puede dejar en blanco el Campo Nif/Cif", vbInformation, "Introduzca valor"
    ElseIf Len(TxtConNif) <> 9 Then
        MsgBox "El Campo Nif/Cif debe tener 9 digitos", vbInformation, "Introduzca valor correcto"
    ElseIf ObjHerramientas.FunCampoTextoRepetido(Trim(TxtConNif), "NIF", "EMPRESAS") = True Then
        If MsgBox("El Nif/Cif ya pertenece a una Empresa, ¿Desea darlo de alta igualmente?", vbInformation + vbYesNo, "Nif/Cif existente") = vbYes Then
            ObjHerramientas.SubCambiarCaracter FrmEmpresas, "'", "´"
            Sql = "INSERT INTO EMPRESAS (EMPRESA,NIF) VALUES ('" & TxtConEmpresa & "','" & TxtConNif & "')"
            Cn.Execute Sql
            CmdBuscar_Click
        End If
    Else
        'Todo Correcto, procedemos al Alta
        If MsgBox("¿Confirma el alta de la Empresa " & TxtConEmpresa & "?", vbQuestion + vbYesNo) = vbYes Then
            ObjHerramientas.SubCambiarCaracter FrmEmpresas, "'", "´"
            Sql = "INSERT INTO EMPRESAS (EMPRESA,NIF) VALUES ('" & TxtConEmpresa & "','" & TxtConNif & "')"
            Cn.Execute Sql
            CmdBuscar_Click
        End If
    End If
End Sub

Private Sub Form_Activate()
    If StrUltimaEmpresa <> "" Then
        'TxtConEmpresa = StrUltimaEmpresa
        TxtConNif = StrUltimaCIF
        CmdBuscar_Click
        ObjHerramientas.SubFocoACaja TxtConNif
    End If
End Sub

Private Sub Form_Load()
    AdoNifs.ConnectionString = CadenaConexion
    GrdEmpresas.Columns(0).width = 4500
    GrdEmpresas.Columns(1).width = 1500
    If Mostrar = True Then
        Check1.value = 1
    Else
        Check1.value = 0
    End If
End Sub

Private Sub GrdEmpresas_DblClick()
    CmdAceptar_Click
End Sub

Private Sub GrdEmpresas_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        CmdAceptar_Click
    End If
End Sub

Private Sub TxtConEmpresa_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 40 Then
        GrdEmpresas.SetFocus
    End If
End Sub

'Private Sub TxtConEmpresa_KeyPress(KeyAscii As Integer)
    'If KeyAscii = 13 Then CmdBuscar_Click
    'CmdBuscar_Click
'End Sub

Private Sub TxtConEmpresa_KeyUp(KeyCode As Integer, Shift As Integer)
    CmdBuscar_Click
End Sub

Private Sub TxtConNif_GotFocus()
    TxtConNif.SelLength = 9
End Sub

Private Sub TxtConNif_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 40 Then
        GrdEmpresas.SetFocus
    End If
End Sub

'Private Sub TxtConNif_KeyPress(KeyAscii As Integer)
    'If KeyAscii = 13 Then CmdBuscar_Click
    'CmdBuscar_Click
'End Sub

Private Sub TxtConNif_KeyUp(KeyCode As Integer, Shift As Integer)
    CmdBuscar_Click
End Sub

Private Sub ModoReposoMantenimiento()
    
    FrmFacturas.CmdManAlta.Enabled = True
    FrmFacturas.CmdManBaja.Enabled = True
    FrmFacturas.CmdManModificar.Enabled = True
    FrmFacturas.CmdManAceptar.Enabled = False
    FrmFacturas.CmdManCancelar.Enabled = False
    FrmFacturas.CmdManApartar.Enabled = False
    FrmFacturas.CmdMaeEmpresas.Enabled = False
    FrmFacturas.CmdMas.Enabled = False
    FrmFacturas.CmdDetAlta.Enabled = False
    FrmFacturas.CmdDetBaja.Enabled = False
    FrmFacturas.CmdDesglose.Enabled = False
    FrmFacturas.CmdDetModificacion.Enabled = False
    FrmFacturas.CmdDetAceptar.Enabled = False
    FrmFacturas.CmdDetCancelar.Enabled = False
    FrmFacturas.FraCabMantenimiento.Enabled = False
    FrmFacturas.CmdExportar.Enabled = True
    FrmFacturas.CmdOrigen.Enabled = True
    FrmFacturas.TabFacturas.TabEnabled(1) = True
    FrmFacturas.TabFacturas.TabEnabled(2) = True
    FrmFacturas.ChkRecMan.Enabled = False
End Sub

Private Sub ModoReposoSiniestro()
    FrmFacturas.Frame4.Visible = False
    FrmFacturas.CmdSinAlta.Enabled = True
    FrmFacturas.CmdSinBaja.Enabled = True
    FrmFacturas.CmdSinModificar.Enabled = True
    FrmFacturas.CmdSinAceptar.Enabled = False
    FrmFacturas.CmdSinCancelar.Enabled = False
    FrmFacturas.CmdSinApartar.Enabled = False
    FrmFacturas.CmdExportar.Enabled = True
    FrmFacturas.CmdMaeEmpresas2.Enabled = False
    FrmFacturas.CmdOrigen.Enabled = True
    FrmFacturas.CmdMas.Enabled = False
    FrmFacturas.TabFacturas.TabEnabled(0) = True
    FrmFacturas.TabFacturas.TabEnabled(2) = True
    FrmFacturas.FraCabSin.Enabled = False
    FrmFacturas.CmdDetSinAlta.Enabled = False
    FrmFacturas.CmdDetSinBaja.Enabled = False
    FrmFacturas.CmdDetSinModificar.Enabled = False
    FrmFacturas.CmdDetSinAceptar.Enabled = True
    FrmFacturas.CmdDetSinCancelar.Enabled = True
    HabilitaSiniestro False
End Sub

Private Sub HabilitaSiniestro(Valor As Boolean)
    FrmFacturas.TxtSinAut.Enabled = Valor
    FrmFacturas.TxtSinBase.Enabled = Valor
    FrmFacturas.TxtSinDes.Enabled = Valor
    FrmFacturas.TxtSinDto.Enabled = Valor
    FrmFacturas.TxtSinFec.Enabled = Valor
    FrmFacturas.TxtSinIva.Enabled = Valor
    FrmFacturas.TxtSinNum.Enabled = Valor
    FrmFacturas.TxtSinTot.Enabled = Valor
    FrmFacturas.CmbSinIva.Enabled = Valor
End Sub

