VERSION 5.00
Begin VB.Form FrmGestionCondEco 
   Caption         =   "Alta de Condicones Económicas"
   ClientHeight    =   5880
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   9450
   LinkTopic       =   "Form1"
   ScaleHeight     =   5880
   ScaleWidth      =   9450
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox TxtFechaDesMaterialCarr 
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   7245
      TabIndex        =   9
      Top             =   2790
      Width           =   1635
   End
   Begin VB.TextBox TxtDesMaterialCarr 
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   3420
      TabIndex        =   8
      Top             =   2790
      Width           =   1635
   End
   Begin VB.CommandButton CmdLimpiarPantalla 
      Caption         =   "Limpiar Pantalla"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   510
      Left            =   6345
      TabIndex        =   17
      Top             =   5175
      Width           =   1725
   End
   Begin VB.CommandButton CmdSalir 
      Caption         =   "Salir"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   510
      Left            =   7245
      TabIndex        =   16
      Top             =   4590
      Width           =   1725
   End
   Begin VB.CommandButton CmdAceptar 
      Caption         =   "Aceptar"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   510
      Left            =   5445
      TabIndex        =   15
      Top             =   4590
      Width           =   1725
   End
   Begin VB.OptionButton OptSiniestros 
      Caption         =   "Siniestros"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   330
      Left            =   7830
      TabIndex        =   31
      Top             =   495
      Width           =   2130
   End
   Begin VB.OptionButton OptMantenimiento 
      Caption         =   "Mantenimiento"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   330
      Left            =   5670
      TabIndex        =   30
      Top             =   495
      Width           =   2130
   End
   Begin VB.TextBox TxtTelefono 
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   7290
      TabIndex        =   14
      Top             =   4140
      Width           =   1635
   End
   Begin VB.TextBox TxtProvincia 
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   4590
      TabIndex        =   13
      Top             =   4140
      Width           =   1635
   End
   Begin VB.TextBox TxtPoblacion 
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   1755
      TabIndex        =   12
      Top             =   4140
      Width           =   1635
   End
   Begin VB.TextBox TxtDireccion 
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   1755
      TabIndex        =   11
      Top             =   3690
      Width           =   7125
   End
   Begin VB.TextBox TxtMarca 
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   1755
      TabIndex        =   10
      Top             =   3240
      Width           =   7125
   End
   Begin VB.TextBox TxtFechaDesManoObraCarr 
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   7245
      TabIndex        =   7
      Top             =   2340
      Width           =   1635
   End
   Begin VB.TextBox TxtDesManoObraCarr 
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   3420
      TabIndex        =   6
      Top             =   2340
      Width           =   1635
   End
   Begin VB.TextBox TxtFechaManoObraCarr 
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   7245
      TabIndex        =   5
      Top             =   1890
      Width           =   1635
   End
   Begin VB.TextBox TxtManoObraCarr 
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   3420
      TabIndex        =   4
      Top             =   1890
      Width           =   1635
   End
   Begin VB.TextBox TxtCif 
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   4590
      TabIndex        =   2
      Top             =   990
      Width           =   1635
   End
   Begin VB.TextBox TxtTaller 
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   1755
      TabIndex        =   3
      Top             =   1440
      Width           =   7125
   End
   Begin VB.TextBox TxtIdExcel 
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   1755
      TabIndex        =   1
      Top             =   990
      Width           =   1635
   End
   Begin VB.Label Label15 
      Alignment       =   1  'Right Justify
      Caption         =   "Fecha de aplicacion "
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   240
      Left            =   5220
      TabIndex        =   33
      Top             =   2835
      Width           =   1995
   End
   Begin VB.Label Label14 
      Alignment       =   1  'Right Justify
      Caption         =   "Dto Material Carroceria"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   240
      Left            =   135
      TabIndex        =   32
      Top             =   2835
      Width           =   3165
   End
   Begin VB.Label Label13 
      Alignment       =   1  'Right Justify
      Caption         =   "Telf"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   240
      Left            =   6255
      TabIndex        =   29
      Top             =   4185
      Width           =   915
   End
   Begin VB.Label Label12 
      Alignment       =   1  'Right Justify
      Caption         =   "Provincia"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   240
      Left            =   3555
      TabIndex        =   28
      Top             =   4185
      Width           =   915
   End
   Begin VB.Label Label11 
      Alignment       =   1  'Right Justify
      Caption         =   "Población"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   240
      Left            =   675
      TabIndex        =   27
      Top             =   4185
      Width           =   960
   End
   Begin VB.Label Label10 
      Alignment       =   1  'Right Justify
      Caption         =   "Dirección"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   240
      Left            =   630
      TabIndex        =   26
      Top             =   3735
      Width           =   1005
   End
   Begin VB.Label Label9 
      Alignment       =   1  'Right Justify
      Caption         =   "Marca"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   240
      Left            =   810
      TabIndex        =   25
      Top             =   3285
      Width           =   825
   End
   Begin VB.Label Label8 
      Alignment       =   1  'Right Justify
      Caption         =   "Fecha de aplicacion "
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   240
      Left            =   5220
      TabIndex        =   24
      Top             =   2385
      Width           =   1995
   End
   Begin VB.Label Label7 
      Alignment       =   1  'Right Justify
      Caption         =   "Dto Mano de Obra Carroceria"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   240
      Left            =   135
      TabIndex        =   23
      Top             =   2385
      Width           =   3165
   End
   Begin VB.Label Label6 
      Alignment       =   1  'Right Justify
      Caption         =   "Fecha de aplicacion "
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   240
      Left            =   4860
      TabIndex        =   22
      Top             =   1935
      Width           =   2355
   End
   Begin VB.Label Label5 
      Alignment       =   1  'Right Justify
      Caption         =   "Mano de Obra Carroceria"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   240
      Left            =   675
      TabIndex        =   21
      Top             =   1935
      Width           =   2625
   End
   Begin VB.Label Label4 
      Alignment       =   1  'Right Justify
      Caption         =   "CIF"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   240
      Left            =   3645
      TabIndex        =   20
      Top             =   1035
      Width           =   825
   End
   Begin VB.Label Label3 
      Alignment       =   1  'Right Justify
      Caption         =   "Taller"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   240
      Left            =   810
      TabIndex        =   19
      Top             =   1485
      Width           =   825
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      BackColor       =   &H00C0FFFF&
      Caption         =   "Alta de Condiciones económicas de los talleres concertados de ALD"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000C0&
      Height          =   375
      Left            =   0
      TabIndex        =   18
      Top             =   0
      Width           =   9420
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Cod. ALD"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   240
      Left            =   675
      TabIndex        =   0
      Top             =   1035
      Width           =   960
   End
End
Attribute VB_Name = "FrmGestionCondEco"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Rs As New ADODB.Recordset
Dim Rs2 As New ADODB.Recordset
Dim Tipo As String

Private Sub CmdAceptar_Click()
If OptMantenimiento.value = False And OptSiniestros.value = False Then
    MsgBox ("Seleccione si se trata de Siniestros o Mantenimiento")
    Exit Sub
Else
    If OptMantenimiento.value = True Then
        Tipo = "MT"
    ElseIf OptSiniestros.value = True Then
        Tipo = "ST"
    End If

End If

If TxtIdExcel.text = "" Then
    MsgBox ("El campo Cod. ALD")
    TxtIdExcel.SetFocus
    Exit Sub
End If

If TxtManoObraCarr.text = "" Then
    MsgBox ("El campo Mano de Obra Carroceria es obligatorio")
    TxtManoObraCarr.SetFocus
    Exit Sub
End If

If TxtFechaManoObraCarr.text = "" Then
    MsgBox ("El campo Fecha de aplicacion  de la Mano de Obra Carroceria es obligatorio")
    TxtFechaManoObraCarr.SetFocus
    Exit Sub
End If

If TxtTaller.text = "" Then
    MsgBox ("El campo taller es obligatorio")
    TxtTaller.SetFocus
    Exit Sub
End If

If TxtMarca.text = "" Then
    MsgBox ("El campo marca es obligatorio")
    TxtMarca.SetFocus
    Exit Sub
End If


Rs.Open "SELECT * FROM condicioneseconomicas_siniestros WHERE  IDEXCEL=" & TxtIdExcel & " AND MARCA='" & Trim(TxtMarca.text) & "'", Cn, 3, 1

If Rs.RecordCount > 0 Then ' SI EL REGISTRO YA EXISTE
        Dim Fecha As Date
        Dim Fecha2 As Date
        Fecha = CDate(TxtFechaManoObraCarr.text)
        Fecha2 = CDate(Rs!FECHA_MANOOBRACARR)
        If CDate(TxtFechaManoObraCarr) <> CDate(Rs!FECHA_MANOOBRACARR) Then  'Or CDate(FechaDesManoObraCarr) <> CDate(Rs!FECHA_DESCMANOOBRACARR) Or CDate(FechaDesMaterialCarr) <> CDate(Rs!FECHA_DESMATERIALCARR) Then
            If Day(Fecha2) = 1 And Month(Fecha2) = 1 And Day(Fecha) = 2 And Month(Fecha) = 1 And Year(Fecha) = Year(Fecha2) Then
                Sql = "UPDATE condicioneseconomicas_siniestros SET IDEXCEL = " & TxtIdExcel
                Sql = Sql & ",CIF=" & "'" & Trim(TxtCif) & "'"
                Sql = Sql & ",TALLER=" & "'" & Trim(TxtTaller) & "'"
                Sql = Sql & ",MANOOBRACARR=" & Replace(TxtManoObraCarr, ",", ".")
                Sql = Sql & ",FECHA_MANOOBRACARR=" & "'" & Trim(TxtFechaManoObraCarr) & "'"
                Sql = Sql & ",DES_MANOOBRACARR=" & Replace(TxtDesManoObraCarr, ",", ".")
                Sql = Sql & ",FECHA_DESCMANOOBRACARR=" & "'" & Trim(TxtFechaDesManoObraCarr) & "'"
                Sql = Sql & ",DES_MATERIALCARR=" & Replace(TxtDesMaterialCarr, ",", ".")
                Sql = Sql & ",FECHA_DESMATERIALCARR=" & "'" & Trim(TxtFechaDesMaterialCarr) & "'"
                Sql = Sql & ",MARCA=" & "'" & Trim(TxtMarca) & "'"
                If TxtProvincia.text <> "" Then
                    Sql = Sql & ",PROVINCIA=" & "'" & Trim(TxtProvincia) & "'"
                Else
                    Sql = Sql & ",PROVINCIA=" & "'" & Rs!Provincia & "'"
                End If
                If TxtPoblacion.text <> "" Then
                    Sql = Sql & ",POBLACION=" & "'" & Trim(TxtPoblacion) & "'"
                Else
                    Sql = Sql & ",POBLACION=" & "'" & Trim(Rs!Poblacion) & "'"
                End If
                If TxtDireccion.text <> "" Then
                    Sql = Sql & ",DIRECCION=" & "'" & Trim(TxtDireccion) & "'"
                Else
                    Sql = Sql & ",DIRECCION=" & "'" & Trim(Rs!Direccion) & "'"
                End If
                If TxtTelefono.text <> "" Then
                    Sql = Sql & ",TELEFONO=" & "'" & Trim(TxtTelefono) & "'"
                Else
                    Sql = Sql & ",TELEFONO=" & "'" & Trim(Rs!Telefono) & "'"
                End If
                Sql = Sql & ",TIPO=" & "'" & Trim(Tipo) & "'"
                Sql = Sql & " WHERE Id=" & Rs!ID
                Cn.Execute Sql
            ElseIf Day(Fecha) = 1 And Month(Fecha) = 1 And Day(Fecha2) = 2 And Month(Fecha2) = 1 And Year(Fecha) = Year(Fecha2) Then
            Else
                Cn.Execute "INSERT INTO condicioneseconomicas_siniestros" & _
                              " (idexcel,CIF, TALLER, MANOOBRACARR, FECHA_MANOOBRACARR, DES_MANOOBRACARR, FECHA_DESCMANOOBRACARR, DES_MATERIALCARR," & _
                              " FECHA_DESMATERIALCARR, MARCA,Provincia,poblacion,direccion,telefono,tipo)" & _
                              " VALUES (" & TxtIdExcel & ",'" & Trim(TxtCif) & "','" & Trim(TxtTaller) & "'," & Replace(TxtManoObraCarr, ",", ".") & _
                              ",'" & Trim(TxtFechaManoObraCarr) & "'," & Replace(TxtDesManoObraCarr, ",", ".") & ",'" & Trim(TxtFechaDesManoObraCarr) & "'," & _
                              Replace(TxtDesMaterialCarr, ",", ".") & _
                              ",'" & Trim(TxtFechaDesMaterialCarr) & "','" & Trim(TxtMarca) & "','"
                              If TxtProvincia.text <> "" Then
                                Sql = Sql & Trim(TxtProvincia) & "','"
                              Else
                                Sql = Sql & Trim(Rs!Provincia) & "','"
                              End If
                              If TxtPoblacion.text <> "" Then
                                Sql = Sql & Trim(TxtPoblacion) & "','"
                              Else
                                Sql = Sql & Trim(Rs!Poblacion) & "','"
                              End If
                              If TxtDireccion.text <> "" Then
                                Sql = Sql & Trim(TxtDireccion) & "','"
                              Else
                                Sql = Sql & Trim(Rs!Direccion) & "','"
                              End If
                              If TxtTelefono.text <> "" Then
                                Sql = Sql & Trim(TxtTelefono) & "','"
                              Else
                                Sql = Sql & Trim(Rs!Telefono) & "','"
                              End If
                              Sql = Sql & Trim(Tipo) & "' )"
            End If
        ElseIf ManoObraCarr <> Rs!ManoObraCarr Or DesManoObraCarr <> Rs!Des_ManoObraCarr Or FechaDesManoObraCarr <> Rs!Fecha_DescManoObraCarr Or DesMaterialCarr <> Rs!Des_MaterialCarr Or FechaDesMaterialCarr <> Rs!Fecha_DesMaterialCarr Or Trim(Marca) <> Rs!Marca Then
            Sql = "INSERT INTO condicioneseconomicas_siniestros" & _
                          " (idexcel,CIF, TALLER, MANOOBRACARR, FECHA_MANOOBRACARR, DES_MANOOBRACARR, FECHA_DESCMANOOBRACARR, DES_MATERIALCARR," & _
                          " FECHA_DESMATERIALCARR, MARCA,Provincia,poblacion,direccion,telefono,tipo)" & _
                          " VALUES (" & TxtIdExcel & ",'" & TxtCif & "','" & TxtTaller & "'," & Replace(TxtManoObraCarr, ",", ".") & ",'" & TxtFechaManoObraCarr & _
                          "'," & Replace(TxtDesManoObraCarr, ",", ".") & ",'" & TxtFechaDesManoObraCarr & "'," & Replace(TxtDesMaterialCarr, ",", ".") & _
                          ",'" & TxtFechaDesMaterialCarr & "','" & Trim(TxtMarca) & "','"

'            Cn.Execute Sql
                          If TxtProvincia.text <> "" Then
                            Sql = Sql & Trim(TxtProvincia) & "','"
                          Else
                            Sql = Sql & Trim(Rs!Provincia) & "','"
                          End If
                          If TxtPoblacion.text <> "" Then
                            Sql = Sql & Trim(TxtPoblacion) & "','"
                          Else
                            Sql = Sql & Trim(Rs!Poblacion) & "','"
                          End If
                          If TxtDireccion.text <> "" Then
                            Sql = Sql & Trim(TxtDireccion) & "','"
                          Else
                            Sql = Sql & Trim(Rs!Direccion) & "','"
                          End If
                          If TxtTelefono.text <> "" Then
                            Sql = Sql & Trim(TxtTelefono) & "','"
                          Else
                            Sql = Sql & Trim(Rs!Telefono) & "','"
                          End If
                          
                          Sql = Sql & Tipo & "' )"
        
                        Cn.Execute Sql
        End If
Else
    Cn.Execute "INSERT INTO condicioneseconomicas_siniestros" & _
                  " (idexcel,CIF, TALLER, MANOOBRACARR, FECHA_MANOOBRACARR, DES_MANOOBRACARR, FECHA_DESCMANOOBRACARR, DES_MATERIALCARR," & _
                  " FECHA_DESMATERIALCARR, MARCA,Provincia,poblacion,direccion,telefono,tipo)" & _
                  " VALUES (" & TxtIdExcel & ",'" & TxtCif & "','" & TxtTaller & "'," & Replace(TxtManoObraCarr, ",", ".") & ",'" & TxtFechaManoObraCarr & _
                  "'," & Replace(TxtDesManoObraCarr, ",", ".") & ",'" & TxtFechaDesManoObraCarr & "'," & Replace(TxtDesMaterialCarr, ",", ".") & _
                  ",'" & TxtFechaDesMaterialCarr & "','" & Trim(TxtMarca) & "','" & Trim(TxtProvincia) & "','" & Trim(TxtPoblacion) & "','" & Trim(TxtDireccion) & _
                  "','" & Trim(TxtTelefono) & "','" & Tipo & "' )"
End If
Rs.Close
MsgBox ("Registro guardado correctamente")
CmdLimpiarPantalla_Click
End Sub

Private Sub CmdLimpiarPantalla_Click()
TxtCif.text = ""
TxtDesManoObraCarr.text = ""
TxtDireccion.text = ""
TxtFechaDesManoObraCarr.text = ""
TxtIdExcel.text = ""
TxtManoObraCarr.text = ""
TxtMarcatext = ""
TxtDesMaterialCarr.text = ""
TxtFechaDesMaterialCarr.text = ""
TxtPoblacion.text = ""
TxtProvincia.text = ""
TxtTaller.text = ""
TxtTelefono.text = ""
TxtFechaManoObraCarr.text = ""
TxtMarca.text = ""
End Sub

Private Sub CmdSalir_Click()
    Unload Me
End Sub
