VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form FrmLogin 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Indexación Facturas ALD v2.0"
   ClientHeight    =   1995
   ClientLeft      =   2040
   ClientTop       =   4485
   ClientWidth     =   10440
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmLogin.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1995
   ScaleWidth      =   10440
   Begin VB.CommandButton CmdGuardar 
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   645
      Left            =   9720
      Picture         =   "frmLogin.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   12
      ToolTipText     =   "Guardar Contraseña"
      Top             =   1080
      Width           =   675
   End
   Begin VB.TextBox TxtNuePass2 
      Alignment       =   1  'Right Justify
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
      IMEMode         =   3  'DISABLE
      Left            =   8280
      MaxLength       =   15
      PasswordChar    =   "*"
      TabIndex        =   10
      Top             =   1260
      Width           =   1335
   End
   Begin VB.TextBox TxtNuePass 
      Alignment       =   1  'Right Justify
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
      IMEMode         =   3  'DISABLE
      Left            =   8280
      MaxLength       =   15
      PasswordChar    =   "*"
      TabIndex        =   8
      Top             =   630
      Width           =   1335
   End
   Begin VB.CommandButton CmdCambiar 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   645
      Left            =   5640
      Picture         =   "frmLogin.frx":0BD4
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Cambiar Contraseña"
      Top             =   240
      Visible         =   0   'False
      Width           =   675
   End
   Begin MSComctlLib.ImageList Img 
      Left            =   3030
      Top             =   60
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   2
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmLogin.frx":1E46
            Key             =   "Bienvenido"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmLogin.frx":2720
            Key             =   "Power"
         EndProperty
      EndProperty
   End
   Begin VB.Timer Tmr 
      Enabled         =   0   'False
      Interval        =   75
      Left            =   5070
      Top             =   360
   End
   Begin VB.CommandButton CmdAceptar 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   645
      Left            =   5610
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Entrar a IsoGes"
      Top             =   1140
      Width           =   675
   End
   Begin VB.TextBox TxtUsuario 
      Alignment       =   1  'Right Justify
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
      Left            =   3630
      MaxLength       =   15
      TabIndex        =   0
      Top             =   630
      Width           =   1335
   End
   Begin VB.TextBox TxtPwd 
      Alignment       =   1  'Right Justify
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
      IMEMode         =   3  'DISABLE
      Left            =   3630
      MaxLength       =   15
      PasswordChar    =   "*"
      TabIndex        =   1
      Top             =   1260
      Width           =   1335
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      Caption         =   "Repite Password"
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
      Left            =   6360
      TabIndex        =   11
      Top             =   1320
      Width           =   1815
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      Caption         =   "Nuevo Password"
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
      Left            =   6360
      TabIndex        =   9
      Top             =   690
      Width           =   1815
   End
   Begin VB.Image ImgScn 
      Height          =   1200
      Left            =   330
      Picture         =   "frmLogin.frx":35FA
      Stretch         =   -1  'True
      Top             =   390
      Width           =   1290
   End
   Begin VB.Label LblNombre 
      Alignment       =   2  'Center
      Height          =   225
      Left            =   1050
      TabIndex        =   6
      Top             =   2730
      Width           =   3615
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      Caption         =   "¡¡¡ Bienvenido !!!"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   1920
      TabIndex        =   5
      Top             =   2280
      Width           =   1845
   End
   Begin VB.Image ImgSaludo 
      Height          =   675
      Left            =   4980
      Top             =   2220
      Width           =   645
   End
   Begin VB.Label Label1 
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
      Left            =   2670
      TabIndex        =   3
      Top             =   690
      Width           =   855
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      Caption         =   "Password"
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
      Left            =   2670
      TabIndex        =   2
      Top             =   1320
      Width           =   855
   End
End
Attribute VB_Name = "FrmLogin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Intentos        As Integer
Public Cambio       As Boolean
Public Correcto     As Boolean

'Dim Encripta        As dsEncrypt

Private Sub CmdAceptar_Click()
'*** Comprobamos Login y Password ***
 Dim Rslogin        As ADODB.Recordset
 Dim Sql            As String
'    If TxtUsuario = Usu And TxtPwd = Clave Then
'        Me.Hide
'        FrmBarraMenu.Show
'        Exit Sub
'    End If
    'Sql = "SELECT IDUSUARIO,NOMBRE,APELLIDOS FROM USUARIOS WHERE USUARIO ='" & TxtUsuario & "' AND (CLAVE ='" & Encripta.Encrypt(LCase(TxtPwd)) & "' OR CLAVE ='" & Encripta.Encrypt(UCase(TxtPwd)) & "')"
    Sql = "SELECT IDUSUARIO,NOMBRE,APELLIDOS,activo FROM USUARIOS WHERE USUARIO ='" & TxtUsuario & "' AND (CLAVE ='" & EncryptString("scn1004", LCase(TxtPwd), 1) & "' OR CLAVE ='" & EncryptString("scn1004", UCase(TxtPwd), 1) & "')"
    Set Rslogin = New ADODB.Recordset
    Correcto = False
    Rslogin.Open Sql, Cn, adOpenStatic, adLockReadOnly
    LogOk = False
    If Rslogin.EOF Or TxtUsuario = "" Or TxtPwd = "" Then
        Intentos = Intentos + 1
        If Intentos = 3 Then
            MsgBox " Tras tres identificaciones incorrectas la aplicación se cierra automáticamente", vbExclamation, "Agotado el número máximo de intentos"
            End
        Else
            MsgBox "Identificación Erronea, introduzca de nuevo los datos", vbExclamation, "Identificación Erronea"
            TxtUsuario = ""
            TxtPwd = ""
            TxtUsuario.SetFocus
        End If
    Else
        'Identificacion Correcta
        ' grabo en el registro de windows quien es el usuario para la proxima vez
        SaveSetting "Isogest 2.0", "Isogest 2.0", "Ultimo_Usuario", TxtUsuario
        'paso los valores del usuari y le paso el control al formulario de la botonera
        IdUsuActivo = Rslogin.Fields("IDUSUARIO")
        NomUsuActivo = Rslogin.Fields("NOMBRE") & " " & Rslogin.Fields("APELLIDOS")
        If Rslogin!ACTIVO = 0 Then
            MsgBox "No puede Usted entrar al sistema ya que en el mismo está registrado que esta de Baja"
            End
        End If
        Rslogin.Close
        Sql = "SELECT DIAS_LIBRES.*,TIPOS_DIASLIBRES.DESCRIPCION AS TIPO FROM DIAS_LIBRES,TIPOS_DIASLIBRES WHERE DIAS_LIBRES.IDTIPODIALIBRE=TIPOS_DIASLIBRES.IDTIPODIALIBRE AND DIAS_LIBRES.IDUSUARIO=" & IdUsuActivo & " AND DIAS_LIBRES.DESDE-1<'" & Date & "' AND DIAS_LIBRES.HASTA>'" & Date & "'"
        Rslogin.Open Sql, Cn, 3, 1
        If Not Rslogin.EOF Then
            MsgBox "No puede Usted entrar al sistema ya que en el mismo está registrado que esta de " & LCase(Rslogin!Tipo)
            End
        End If
        'NomEmpresa = GetFromIni("Configuracion", "NombreEmpresa")
        Tmr.Enabled = True
        LblNombre.Caption = NomUsuActivo
        Correcto = True
        LogOk = True
    End If
    Rslogin.Close
    Set Rslogin = Nothing
End Sub

Private Sub CmdCambiar_Click()
    Me.width = 10530
    TxtNuePass.text = ""
    TxtNuePass2.text = ""
    TxtUsuario.SetFocus
    CmdGuardar.Enabled = True
End Sub

Private Sub CmdGuardar_Click()
 Dim Rslogin        As ADODB.Recordset
 Dim Sql            As String
 
    If TxtUsuario = "" Then
        MsgBox "Debe colocar el nombre de usuario"
        Exit Sub
    End If
    If TxtPwd = "" Then
        MsgBox "Debe colocar el nombre de password actual"
        Exit Sub
    End If
    If TxtNuePass = "" Then
        MsgBox "Debe colocar el nuevo password"
        Exit Sub
    End If
    If TxtNuePass2 = "" Then
        MsgBox "Debe confirmar el password"
        Exit Sub
    End If
    If TxtNuePass2 <> TxtNuePass Then
        MsgBox "No coincide la confirmación del password"
        Exit Sub
    End If
    Sql = "SELECT IDUSUARIO,NOMBRE,APELLIDOS FROM USUARIOS WHERE USUARIO ='" & TxtUsuario & "' AND CLAVE ='" & EncryptString("scn1004", TxtPwd, 1) & "'"
    Set Rslogin = New ADODB.Recordset
    Rslogin.Open Sql, Cn, adOpenStatic, adLockReadOnly
    If Rslogin.EOF Then
        MsgBox "Debe ingresar el password actual correcto"
        Rslogin.Close
        Exit Sub
    End If
    Rslogin.Close
    Cn.Execute "UPDATE USUARIOS SET CLAVE ='" & EncryptString("scn1004", TxtNuePass, 1) & "' WHERE USUARIO ='" & TxtUsuario & "'"
    Me.width = 6600
    TxtPwd = TxtNuePass
    CmdAceptar_Click
    
End Sub

Private Sub Form_Activate()
 Dim antes As String
    Correcto = False
    TxtPwd = ""
' vemos si es el mismo usuario y lo dejamos pasar sin pedir la contraseña
    'TxtUsuario = GetDatoString(HKEY_CURRENT_USER, "Software\SCN Sistemas, S.L.\Isogest2.0", "Ultimo_Usuario")
    TxtUsuario = GetSetting("Isogest 2.0", "Isogest 2.0", "Ultimo_Usuario")
    If TxtUsuario <> "" Then
        TxtPwd.SetFocus
    Else
        TxtUsuario.SetFocus
    End If
    If Cambio Then
        CmdCambiar.Visible = True
    End If
End Sub

Private Sub Form_Load()
Dim cad As String
Dim tim As Double

    If App.PrevInstance Then
        MsgBox "Esta aplicación se encuentra ejecutandose en este ordenador" & Chr(13) & "Verfiquelo ya que no es aconsejable hacerlo"
        End
    End If
    Me.width = 6600
    If Cambio Then
        CmdCambiar.Visible = True
    End If
    CmdAceptar.Picture = Img.ListImages("Power").Picture
    FrmLogin.Icon = Img.ListImages("Power").Picture
    ImgSaludo.Picture = Img.ListImages("Bienvenido").Picture
    
''*** CONECTAMOS AL ACCESS ***
'    ConectarINI
'    BD = GetFromIni("Bases de Datos", "BaseDatos")
'    CadCon = GetFromIni("SQL Server", "CadenaConexion")
'    vIni.Close
''*** CONECTAMOS AL GESTOR DE BD DE LA APLICACION ***
'    On Error Resume Next
     cad = CadenaConexion
'    Cn.Open
' vemos si es la base local y lo dejamos pasar sin pedir la contraseña
    If InStr(UCase(cad), "LOCAL") > 0 Then
        IdUsuActivo = 139
        Unload Me
    End If
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        
    If Cambio Then
        Unload Me
    ElseIf Not Correcto Then
        End
    End If
End Sub

Private Sub Tmr_Timer()
    If FrmLogin.height < 3885 Then
        FrmLogin.height = FrmLogin.height + 50
    Else
        Me.height = 2400
        Tmr.Enabled = False
        Unload Me
    End If
End Sub

Private Sub TxtPwd_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        CmdAceptar_Click
    End If
End Sub
Private Sub TxtPwd_GotFocus()
    TxtPwd.SelStart = 0
    TxtPwd.SelLength = Len(TxtPwd.text)
End Sub
Private Sub TxtUsuario_GotFocus()
    TxtUsuario.SelStart = 0
    TxtUsuario.SelLength = Len(TxtUsuario.text)
End Sub
