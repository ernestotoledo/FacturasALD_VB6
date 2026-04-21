VERSION 5.00
Begin VB.Form FrmAyuda 
   Caption         =   "Ayuda "
   ClientHeight    =   6345
   ClientLeft      =   1155
   ClientTop       =   1545
   ClientWidth     =   7575
   Icon            =   "FrmAyuda.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   6345
   ScaleWidth      =   7575
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton CmdSalir 
      Caption         =   "Salir"
      Height          =   730
      Left            =   6690
      Picture         =   "FrmAyuda.frx":014A
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   5430
      Width           =   730
   End
   Begin VB.Frame Frame1 
      Caption         =   "Teclas de acceso Directo"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5145
      Left            =   930
      TabIndex        =   0
      Top             =   510
      Width           =   5595
      Begin VB.Label Label3 
         Caption         =   "F12  = Guardar Factura y comenzar nueva "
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
         Left            =   660
         TabIndex        =   4
         Top             =   1470
         Width           =   3855
      End
      Begin VB.Label Label2 
         Caption         =   "F10  = Iniciar nueva  línea de Detalle de Factura"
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
         Left            =   660
         TabIndex        =   3
         Top             =   1080
         Width           =   4035
      End
      Begin VB.Label Label1 
         Caption         =   "F9  = Guardar línea de Detalle de Factura"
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
         Left            =   660
         TabIndex        =   2
         Top             =   690
         Width           =   3945
      End
   End
End
Attribute VB_Name = "FrmAyuda"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub CmdSalir_Click()
    Unload Me
End Sub
