VERSION 5.00
Begin VB.Form FrmDesglose 
   Caption         =   "Form1"
   ClientHeight    =   4095
   ClientLeft      =   2580
   ClientTop       =   2730
   ClientWidth     =   10095
   LinkTopic       =   "Form1"
   ScaleHeight     =   4095
   ScaleWidth      =   10095
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton CmdDesglose3 
      Caption         =   "Desglose3"
      Height          =   555
      Left            =   3150
      TabIndex        =   3
      Top             =   2190
      Width           =   3285
   End
   Begin VB.CommandButton CmdDesglose2 
      Caption         =   "Desglose2"
      Height          =   555
      Left            =   3150
      TabIndex        =   2
      Top             =   1650
      Width           =   3285
   End
   Begin VB.CommandButton CmdDesglose1 
      Caption         =   "Desglose1"
      Height          =   555
      Left            =   3150
      TabIndex        =   1
      Top             =   1110
      Width           =   3285
   End
   Begin VB.CommandButton CmdSalir 
      Caption         =   "Salir"
      Height          =   495
      Left            =   8190
      TabIndex        =   0
      Top             =   3270
      Width           =   1545
   End
   Begin VB.Label LblConta 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   3960
      TabIndex        =   4
      Top             =   3420
      Width           =   1725
   End
End
Attribute VB_Name = "FrmDesglose"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub CmdDesglose1_Click()
 Dim RstOrigen              As ADODB.Recordset
 Dim StrOrigen              As String
 Dim StrDestino             As String
 Dim DouContador            As Double
    StrOrigen = "SELECT DISTINCT ([Desglose 1º Nivel]) FROM D1"
    Set RstOrigen = New ADODB.Recordset
    RstOrigen.Open StrOrigen, Cn, adOpenStatic, adLockReadOnly
    DouContador = 1
    LblConta = DouContador
    LblConta.Refresh
    While Not RstOrigen.EOF
        StrDestino = "INSERT INTO DESGLOSE1 (IDDESGLOSE1,DESCRIPCION) VALUES (" & DouContador & ",'" & RstOrigen.Fields(0) & "')"
        Cn.Execute StrDestino
        DouContador = DouContador + 1
        LblConta = DouContador
        LblConta.Refresh
        RstOrigen.MoveNext
    Wend
    MsgBox " - Importación terminada - "
    RstOrigen.Close
    Set RstOrigen = Nothing
End Sub

Private Sub CmdDesglose2_Click()
 Dim RstD2                  As ADODB.Recordset
 Dim RstD1                  As ADODB.Recordset
 Dim StrD1                  As String
 Dim StrD2                  As String
 Dim StrInsert              As String
 Dim DouContador            As Double
 Dim DouIdDeglose1          As Double
 
    StrD2 = "SELECT DISTINCT(Desglose2) FROM D2"
    Set RstD2 = New ADODB.Recordset
    RstD2.Open StrD2, Cn, adOpenStatic, adLockReadOnly
    Set RstD1 = New ADODB.Recordset
    DouContador = 1
    While Not RstD2.EOF
        StrD1 = "SELECT Desglose1,Desglose2 FROM D2 WHERE Desglose2='" & RstD2.Fields("Desglose2") & "'"
        RstD1.Open StrD1, Cn, adOpenStatic, adLockReadOnly
        DouIdDeglose1 = DameIdDesglose1(RstD1.Fields("Desglose1"))
        StrInsert = "INSERT INTO DESGLOSE2 (IDDESGLOSE2,IDDESGLOSE1,DESCRIPCION) VALUES " & _
                  "(" & DouContador & "," & DouIdDeglose1 & ",'" & RstD2.Fields("Desglose2") & "')"
        Cn.Execute StrInsert
        RstD1.Close
        LblConta.Caption = DouContador
        LblConta.Refresh
        DouContador = DouContador + 1
        RstD2.MoveNext
    Wend
End Sub

Private Sub CmdDesglose3_Click()
 Dim RstD3                  As ADODB.Recordset
 Dim StrD3                  As String
 Dim StrInsert              As String
 Dim DouContador            As Double
 Dim DouIdDeglose2          As Double
 
    StrD3 = "SELECT Desglose2,Desglose3,Codigo FROM D3"
    Set RstD3 = New ADODB.Recordset
    RstD3.Open StrD3, Cn, adOpenStatic, adLockReadOnly
    DouContador = 1
    While Not RstD3.EOF
        DouIdDeglose2 = DameIdDesglose2(RstD3.Fields("Desglose2"))
        StrInsert = "INSERT INTO DESGLOSE3 (IDDESGLOSE3,IDDESGLOSE2,DESCRIPCION,CODIGO) VALUES " & _
                  "(" & DouContador & "," & DouIdDeglose2 & ",'" & RstD3.Fields("Desglose3") & "'" & _
                  ",'" & RstD3.Fields("Codigo") & "')"
        Cn.Execute StrInsert
        LblConta.Caption = DouContador
        LblConta.Refresh
        DouContador = DouContador + 1
        RstD3.MoveNext
    Wend
End Sub

Private Sub CmdSalir_Click()
    Unload Me
End Sub

Private Function DameIdDesglose1(Desglose1 As String)
 Dim RstDesglose1               As ADODB.Recordset
 Dim StrDesglose1               As String
 
    StrDesglose1 = "SELECT IDDESGLOSE1 FROM DESGLOSE1 WHERE DESCRIPCION ='" & Desglose1 & "'"
    Set RstDesglose1 = New ADODB.Recordset
    RstDesglose1.Open StrDesglose1, Cn, adOpenStatic, adLockReadOnly
    DameIdDesglose1 = RstDesglose1.Fields("IDDESGLOSE1")
    RstDesglose1.Close
    Set RstDesglose1 = Nothing
End Function

Private Function DameIdDesglose2(Desglose2 As String)
 Dim RstDesglose2               As ADODB.Recordset
 Dim StrDesglose2               As String
 
    StrDesglose2 = "SELECT IDDESGLOSE2 FROM DESGLOSE2 WHERE DESCRIPCION ='" & Desglose2 & "'"
    Set RstDesglose2 = New ADODB.Recordset
    RstDesglose2.Open StrDesglose2, Cn, adOpenStatic, adLockReadOnly
    DameIdDesglose2 = RstDesglose2.Fields("IDDESGLOSE2")
    RstDesglose2.Close
    Set RstDesglose2 = Nothing
End Function
