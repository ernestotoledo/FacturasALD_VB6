VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmNif 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Alta de NIF"
   ClientHeight    =   1800
   ClientLeft      =   4230
   ClientTop       =   3825
   ClientWidth     =   5085
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1800
   ScaleWidth      =   5085
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton CmdCancelar 
      Height          =   400
      Left            =   4560
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Cancelar"
      Top             =   1170
      Width           =   400
   End
   Begin VB.CommandButton CmdAceptar 
      Height          =   400
      Left            =   4170
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Alta de NIF"
      Top             =   1170
      Width           =   400
   End
   Begin VB.TextBox TxtNif 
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
      Height          =   345
      Left            =   1440
      MaxLength       =   9
      TabIndex        =   0
      Top             =   570
      Width           =   2355
   End
   Begin MSComctlLib.ImageList Img16 
      Left            =   750
      Top             =   1170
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
            Picture         =   "FrmNif.frx":0000
            Key             =   "Aceptar"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FrmNif.frx":015A
            Key             =   "Cancelar"
         EndProperty
      EndProperty
   End
   Begin VB.Label Label1 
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
      Left            =   720
      TabIndex        =   1
      Top             =   630
      Width           =   645
   End
End
Attribute VB_Name = "FrmNif"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub CmdAceptar_Click()
 Dim IdNif          As Double
 Dim Sql            As String
 Dim Nif            As String
    If TxtNif = "" Then
        MsgBox "No puede dejar el Nif en blanco", vbInformation, "Introduzca valor"
    Else
        If MsgBox("Confirma el alta del Nif: " & TxtNif, vbQuestion + vbYesNo, "Confirmación de Alta") = vbYes Then
            IdNif = ObjHerramientas.FunAutoNumerico("NIFS")
            If IdNif = -1 Then
                MsgBox "Hay otro usuario realizando un alta de Nif, Inténtelo de nuevo", vbInformation, "No se puede realizar el alta en este momento"
            Else
                Nif = Replace(TxtNif, "'", "")
                Sql = "INSERT INTO NIFS (IDNIF,NIF) VALUES (" & IdNif & ",'" & Nif & "')"
                Cn.Execute Sql
                Unload Me
            End If
        End If
    End If
End Sub

Private Sub CmdCancelar_Click()
    Unload Me
End Sub

Private Sub Form_Activate()
    TxtNif = ""
End Sub

Private Sub Form_Load()
    CmdAceptar.Picture = Img16.ListImages("Aceptar").Picture
    CmdCancelar.Picture = Img16.ListImages("Cancelar").Picture
End Sub

