VERSION 5.00
Object = "{FD1D2C84-4E8F-44D5-B4CB-18C9D294828C}#1.17#0"; "AxIDOC.ocx"
Begin VB.Form FrmFich 
   Caption         =   "Sustitución de Ficheros"
   ClientHeight    =   8505
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4470
   LinkTopic       =   "Form1"
   ScaleHeight     =   8505
   ScaleWidth      =   4470
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Enabled         =   0   'False
      Height          =   3525
      Left            =   180
      TabIndex        =   3
      Top             =   0
      Width           =   4065
      Begin VB.DriveListBox Drive1 
         Height          =   315
         Left            =   45
         TabIndex        =   5
         Top             =   180
         Width           =   3975
      End
      Begin VB.DirListBox Dir1 
         Height          =   2790
         Left            =   45
         TabIndex        =   4
         Top             =   585
         Width           =   3975
      End
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "Cancelar"
      Height          =   465
      Left            =   2925
      TabIndex        =   2
      Top             =   7875
      Width           =   1320
   End
   Begin VB.CommandButton CmdAceptar 
      Caption         =   "Aceptar"
      Height          =   465
      Left            =   225
      TabIndex        =   1
      Top             =   7875
      Width           =   1320
   End
   Begin VB.FileListBox File1 
      Height          =   4185
      Left            =   180
      Pattern         =   "*.TIF"
      TabIndex        =   0
      Top             =   3600
      Width           =   4065
   End
   Begin AxIDOC.scnIDOC IDOC 
      Height          =   360
      Left            =   1665
      TabIndex        =   6
      Top             =   7875
      Visible         =   0   'False
      Width           =   1140
      _ExtentX        =   2011
      _ExtentY        =   635
   End
End
Attribute VB_Name = "FrmFich"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CmdAceptar_Click()
    Dim Rs As New ADODB.Recordset
    Dim RutaTif As String
    Dim RutaVolumen As String
    
    Rs.Open "select * from tif where idfichero=" & IdFicheroSustituir, Cn, 3, 1
        RutaTif = Rs!RutaOrigen & Rs!NOMBREFICHERO
        If Rs!TipoFactura = "S" Then
            Tabla = "VOL_SINIESTROS"
        Else
            Tabla = "VOL_MANTENIMIENTOS"
        End If
        IdFicha = Rs!IdFactura
        Pagina = Rs!npag
        If Not IsNull(Rs!IdObj) Or Rs!IdObj = "" Then ' si ya es IDOC
            RutaVolumen = IDOC.ImagenObjeto(Tabla, IdFicha, Pagina)
            FileCopy (Dir1.Path & "\" & File1.filename), (RutaVolumen)
            Kill RutaTif
            FileCopy (Dir1.Path & "\" & File1.filename), (RutaTif)
            Kill Dir1.Path & "\" & File1.filename
            Cn.Execute "DELETE FROM TIF WHERE RUTAORIGEN='" & Dir1.Path & "\' AND  NOMBREFICHERO='" & File1.filename & "'"
            FrmFacturas.Refresh
        Else
            Kill RutaTif
            FileCopy (Dir1.Path & "\" & File1.filename), (RutaTif)
            Kill Dir1.Path & "\" & File1.filename
            Cn.Execute "DELETE FROM TIF WHERE RUTAORIGEN='" & Dir1.Path & "\' AND  NOMBREFICHERO='" & File1.filename & "'"
            FrmFacturas.Refresh
            FrmFacturas.Refresh
        End If
    Rs.Close
FrmFacturas.AdoFicheros.Refresh
MsgBox ("Imagen sustituida")
End Sub

Private Sub CmdCancelar_Click()
    Unload Me
End Sub

Private Sub Dir1_Change()
    On Error Resume Next
    File1.Path = Dir1.Path

End Sub

Private Sub Form_Load()
    Drive1.Drive = FrmFacturas.Drive1.Drive
    Dir1.Path = FrmFacturas.Dir1.Path
    CadCon = "dsn=FacturasAld;User ID=usuarioscn;pwd=Scn*28860"
    IDOC.CadenaConexion = CadCon
    IDOC.CargarVolumenes

End Sub
