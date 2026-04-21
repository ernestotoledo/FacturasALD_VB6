VERSION 5.00
Object = "{FD1D2C84-4E8F-44D5-B4CB-18C9D294828C}#1.17#0"; "AxIDOC.ocx"
Begin VB.Form FrmApartar 
   BackColor       =   &H00FF8080&
   Caption         =   "Apartar Factura"
   ClientHeight    =   2520
   ClientLeft      =   2235
   ClientTop       =   5115
   ClientWidth     =   8805
   Icon            =   "FrmApartarFactura.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   2520
   ScaleWidth      =   8805
   StartUpPosition =   2  'CenterScreen
   Begin AxIDOC.scnIDOC IDOC 
      Height          =   375
      Left            =   3240
      TabIndex        =   7
      Top             =   2040
      Visible         =   0   'False
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   661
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
      Left            =   7920
      Picture         =   "FrmApartarFactura.frx":014A
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   1770
      Width           =   745
   End
   Begin VB.TextBox TxtTipo 
      Height          =   345
      Left            =   810
      TabIndex        =   5
      Top             =   2130
      Visible         =   0   'False
      Width           =   915
   End
   Begin VB.CommandButton CmdAceptar 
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
      Left            =   7140
      Picture         =   "FrmApartarFactura.frx":06D4
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   1770
      Width           =   745
   End
   Begin VB.CommandButton CmdMaeMotivos 
      Height          =   345
      Left            =   7200
      Picture         =   "FrmApartarFactura.frx":081E
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Edicion de Motivos"
      Top             =   1140
      Width           =   375
   End
   Begin VB.ComboBox CmbMotivo 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   2280
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   1140
      Width           =   4815
   End
   Begin VB.Label Label2 
      BackColor       =   &H00FF8080&
      Caption         =   "Sólo se apartan facturas en casos excepcionales y se debe reflejar un                  motivo por el que la factura es apartada."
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
      Height          =   525
      Left            =   1620
      TabIndex        =   6
      Top             =   360
      Width           =   5685
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FF8080&
      Caption         =   "Motivo"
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
      Height          =   285
      Left            =   1290
      TabIndex        =   3
      Top             =   1200
      Width           =   885
   End
End
Attribute VB_Name = "FrmApartar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'Public IdFactura           As Double
Dim RutaFactura         As String
Dim SaleBien            As Boolean
Public Property Let PrpIdFactura(DouIdFactura As Double)
    IdFactura = DouIdFactura
End Property

Public Property Let PrpRutaFactura(StrRutaFactura As String)
    RutaFactura = StrRutaFactura
End Property

Private Sub CmdMaeMotivos_Click()
 Dim ObjMaestro As Maestros.ClsMaestros
 
    Set ObjMaestro = New Maestros.ClsMaestros
    ObjMaestro.PrPTabla = "MOTIVOS"
    ObjMaestro.PrpCampoClave = "IDMOTIVO"
    ObjMaestro.PrpTablaDependiente = "FACTURAS_RECHAZADAS"
    ObjMaestro.PrpCn = CadenaConexion
    ObjHerramientas.SubCargaListaCombo "MOTIVOS", "DESCRIPCION", "IDMOTIVO", CmbMotivo
    Set ObjMaestro = Nothing
End Sub

Private Sub Form_Load()
    SaleBien = False
    IDOC.CadenaConexion = CadenaConexion
    IDOC.CargarVolumenes
    ObjHerramientas.SubCargaComboListaConWhere "VIGENTE='S'", "MOTIVOS", "DESCRIPCION", "IDMOTIVO", CmbMotivo
End Sub

Private Sub CmdAceptar_Click()
    Dim Ruta                As String
    Dim Rs As ADODB.Recordset
    Dim Rs2 As New ADODB.Recordset
    Dim bo As Variant
    Dim I As Integer
    Dim Fichero As Double
    Dim IdObj As Double
    Dim R As New ADODB.Recordset
    Dim FicheroExiste As String
    Dim II As Double
    If CmbMotivo.ListIndex = -1 Then
        MsgBox "Debe Seleccionar un motivo para apartar de la Factura", vbInformation, "Seleccione motivo"
        CmbMotivo.SetFocus
    Else
'        FrmFacturas.AdoFicheros.Recordset.MoveNext
'        FrmFacturas.AdoFicheros.Recordset.MovePrevious
'        Set Rs = FrmFacturas.AdoFicheros.Recordset.Clone
'        Rs.Filter = "ELIGE<>0"
'        If Rs.RecordCount = 0 Or FrmFacturas.lblpag3.Caption = Str(0) Or FrmFacturas.lblpag3.Caption = "" Then
'            MsgBox "No se puede grabar un factura sin imagen asociada. por favor seleccione la imagen a indexar"
'            Unload Me
'            Exit Sub
'        End If
'        Set Rs = Nothing
        I = 0
        If FrmFacturas.TabFacturas.Tab = 1 Then
            FrmFacturas.ApartarSiniestro CmbMotivo.ItemData(CmbMotivo.ListIndex)
        Else
            FrmFacturas.ApartarMantenimiento CmbMotivo.ItemData(CmbMotivo.ListIndex)
        End If
        
        If Modi = True Then
            FrmFacturas.AdoFicheros.RecordSource = " select * from auxiliar" & IdUsuActivo & " order by nombrefichero"
            FrmFacturas.AdoFicheros.Refresh
            FrmFacturas.AdoFicheros.Refresh
            R.Open "select max(id) from auxiliar" & IdUsuActivo & " where estado<>'I'", Cn, 3, 1
                On Error Resume Next
                FrmFacturas.AdoFicheros.Recordset.Move R(0), 0
            R.Close
            
            Modi = False
            IdFactura = -1
            SaleBien = True
            Unload Me
            Exit Sub
        End If
        
        If Not FrmFacturas.AdoFicheros.Recordset.EOF Then
            Set Rs = FrmFacturas.AdoFicheros.Recordset.Clone
            Rs.Filter = "ELIGE<>0"
            If Rs.RecordCount > 0 Then
                Dim TipoFactura As String
                II = 0
                Do Until Rs.EOF
                    II = II + 1
                    Ruta = FrmFacturas.Dir1.Path
                    If right(Ruta, 1) <> "\" Then Ruta = Ruta & "\"
                    Ruta = Ruta & Rs("nombreFICHERO")
                    Fichero = Rs!ID
                    Select Case FrmFacturas.TabFacturas.Tab
                        Case 0
                            TipoFactura = "M"
'                            'Indexar Factura de Mantenimiento
'                            'IDOC.IndexarIDOC "VOL_RECHA_MANT", IdFactura, IDOC.IdVOlumenIDOC("VOL_RECHA_MANT"), Ruta, "", ""
'                            IDOC.IndexarIDOC "VOL_MANTENIMIENTOS", IdFactura, IDOC.IdVOlumenIDOC("VOL_MANTENIMIENTOS"), Ruta, Fichero, Time
'                            TipoFactura = "M"
'                            FicheroExiste = IDOC.ImagenObjeto("VOL_MANTENIMIENTOS", IdFactura, II)
'                            If (Dir(FicheroExiste)) = "" Then
'                                MsgBox "El fichero no se ha indexado correctamente, por favor compruebe la exitencia del siguiente fichero " & FicheroExiste
'                            End If
'
                      Case 1
                            TipoFactura = "S"
'                            'Indexar Factura de Siniestro
'                            'IDOC.IndexarIDOC "VOL_RECHA_SIN", IdFactura, IDOC.IdVOlumenIDOC("VOL_SINIESTROS"), Ruta, "", ""
'                            IDOC.IndexarIDOC "VOL_SINIESTROS", IdFactura, IDOC.IdVOlumenIDOC("VOL_MANTENIMIENTOS"), Ruta, Fichero, Time
'                            TipoFactura = "S"
'                            FicheroExiste = IDOC.ImagenObjeto("VOL_SINIESTROS", IdFactura, II)
'                            If (Dir(FicheroExiste)) = "" Then
'                                MsgBox "El fichero no se ha indexado correctamente, por favor compruebe la exitencia del siguiente fichero " & FicheroExiste
'                            End If
                    
                    End Select
'                    Rs2.Open "select max(idobj) from e_obje00 where comentario='" & Fichero & "'", Cn, 3, 1
'                        IdObj = Rs2(0)
'                    Rs2.Close
                    Cn.Execute "update auxiliar" & IdUsuActivo & " set estado='R', idobj=" & IdObj & " where ID=" & Fichero
                    Rs2.Open "select * from auxiliar" & IdUsuActivo & " where  ID=" & Rs!ID, Cn, 3, 1
                    If Not Rs2.EOF Then
                        Cn.Execute "update TIF set estado='R', IDUSUARIO=" & IdUsuActivo & ", IDFACTURA=" & IdFactura & ",TIPOFACTURA='" & TipoFactura & "',FECHA=GETDATE(),IDOC='N', NPAG=" & II & " where IDFICHERO=" & Rs!IDFICHERO
                        'Cn.Execute "update TIF set estado='R', idobj=" & IdObj & ",IDUSUARIO=" & IdUsuActivo & ", IDFACTURA=" & IdFactura & ",TIPOFACTURA='" & TipoFactura & "',FECHA='" & Date & "' where IDFICHERO=" & Rs!IDFICHERO
                    End If
                    Rs2.Close
                    Rs.MoveNext
                    'II = I + 1
                Loop
                Cn.Execute "update auxiliar" & IdUsuActivo & " set elige=0"
            Else
                Rs2.Open "select * from " & IIf(FrmFacturas.TabFacturas.Tab = 0, "FACTURAS_MANTENIMIENTO", "FACTURAS_SINIESTRO") & " where idfactura=" & IdFactura, Cn, 3, 1
                If Rs2.EOF Then
                    MsgBox "Debe seleccionar los ficheros a agregar a la factura"
                Else
                    FrmFacturas.ApartarSiniestro CmbMotivo.ItemData(CmbMotivo.ListIndex)
                End If
                Rs2.Close
            End If
            Rs.Close
            Set Rs = Nothing
        End If
         SaleBien = True
         If FrmFacturas.LblMotivo.Visible = True Then
            FrmFacturas.LblMotivo.Visible = False
         End If
         Unload Me
        
    End If
    
    FrmFacturas.AdoFicheros.RecordSource = " select * from auxiliar" & IdUsuActivo & " order by nombrefichero"
    FrmFacturas.AdoFicheros.Refresh
    
    
    FrmFacturas.AdoFicheros.Refresh
    R.Open "select max(id) from auxiliar" & IdUsuActivo & " where estado<>'I'", Cn, 3, 1
        On Error Resume Next
        FrmFacturas.AdoFicheros.Recordset.Move R(0), 0
    R.Close
    IdFactura = -1
End Sub

Private Sub CmdCancelar_Click()
    Dim Rs As New ADODB.Recordset
    Dim Rs2 As New ADODB.Recordset
    TxtTipo = ""
    Select Case FrmFacturas.TabFacturas.Tab
        Case 0
            Cn.Execute "delete from facturas_rechazadas where idfactura=" & IdFactura & " and tipo='MANTENIMIENTO'"
            Cn.Execute " update facturas_MANTENIMIENTO set rechazada='N' where idfactura=" & IdFactura
            Rs.Open "select * from e_obje00 where idficha=" & IdFactura & " and idtbl=1", Cn, 3, 1
            Do While Not Rs.EOF
                Cn.Execute "update TIF set estado='T' where IDFACTURA=" & IdFactura & " AND TIPOFACTURA='M' "
                Rs2.Open "select * from tif where IDFACTURA=" & IdFactura & " AND TIPOFACTURA='S' ", Cn, 3, 1
                Do While Not Rs2.EOF
                    Cn.Execute "update auxiliar" & IdUsuario & " set estado='T' where idfichero=" & Rs2!IDFICHERO
                    Rs2.MoveNext
                Loop
                Rs2.Close
                'Rs.Close
                Rs.MoveNext
            Loop
            Rs.Close
      Case 1
            Cn.Execute "delete from facturas_rechazadas where idfactura=" & IdFactura & " and tipo='SINIESTRO'"
            Cn.Execute " update facturas_siniestro set rechazada='N' where idfactura=" & IdFactura
            Rs.Open "select * from e_obje00 where idficha=" & IdFactura & " and idtbl=2", Cn, 3, 1
            Do While Not Rs.EOF
                Cn.Execute "update TIF set estado='T' where IDFACTURA=" & IdFactura & " AND TIPOFACTURA='S' "
                Rs2.Open "select * from tif where IDFACTURA=" & IdFactura & " AND TIPOFACTURA='S' ", Cn, 3, 1
                Do While Not Rs2.EOF
                    Cn.Execute "update auxiliar" & IdUsuActivo & " set estado='T' where idfichero=" & Rs2!IDFICHERO
                    Rs2.MoveNext
                Loop
                Rs2.Close
                'Rs.Close
                Rs.MoveNext
            Loop
            Rs.Close
        End Select
    FrmFacturas.AdoFicheros.Refresh
    Unload Me
End Sub


Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    FrmFacturas.LoRechazo = SaleBien
End Sub

