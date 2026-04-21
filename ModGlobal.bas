Attribute VB_Name = "ModGlobal"


Option Explicit

Public Cn                      As ADODB.Connection
Public ObjHerramientas         As Herramientas.ClsHerramientas
Public Clavex As String * 12
Public CadenaConexion As String
Public IdUsuActivo As Double
Public NomUsuActivo As String
Public LogOk As Boolean
'Variables para iniciar el Formulario de Búsquedas con el Nif de la última búsqueda
'Asi si vienen varias facturas seguidas del mismo cliente no hay que teclearlo
Public StrUltimaEmpresa        As String
Public StrUltimaCIF        As String
Public IdUsuario As Double
Public IdFactura           As Double
Public Modi As Boolean
Public Eliminar As Boolean
Public Mostrar As Boolean
Public RutaExcel2 As String
  Public Entrega As String
  Public Clave As String
  Public FechaEnvio As String
  'Public FechaRealizacion As String
  Public FechaRealizacion As Date
  Public FacIndexadas As Double
  Public FacRev As Double
  Public FacRech As Double
  Public ImaFacRech As Double
  Public FacInc As Double
  Public TotFac As Double
  Public TotFacRECH As Double
  Public RutaFich As String
  Public IdFicher As Double
  Public Lon As Double
  Public LonTotal As Double
  Public Ruta As String
  Public Tipo As String
  Public FacTras As Double
  Public SqlWhere As String
Public IdFicheroSustituir As Double
Public Claves As Double
Public Entregas As Double
Public Mantenimiento As Double
Public Siniestros As Double
Public MediaClave As Double
Public MediaClaveMantenimiento As Double
Public MediaClaveSiniestro As Double

Public RutaExcel As String
Public ClaveF As String * 12
Dim Dias As Double
  
Declare Function GetWindowsDirectory Lib "kernel32" Alias "GetWindowsDirectoryA" (ByVal lpBuffer As String, ByVal nSize As Long) As Long
Function DirectorioWindows() As String
   Dim ret As Long
   Dim Cadena As String * 255
   'Rellenamos la cadena con espacios
   Cadena = Space(255)
   'Llamamos a la función, y le indicamos en su segundo
   'parámetro la longitud de la cadena (255)
   ret = GetWindowsDirectory(Cadena, 255)
   'Si el retorno es distinto que cero, anduvo todo bien,
   'y en ese caso  la cadena. En caso contrario
   'hacemos que nuestra función devuelva una cadena vacía
   If ret <> 0 Then
      Cadena = left(Cadena, InStr(Cadena, vbNullChar) - 1)
      DirectorioWindows = RTrim(Cadena)
   Else
      Cadena = " & c & "
   End If
End Function

Public Function Bloquea(Tabla As String, bloq As Boolean) As Boolean
    On Error Resume Next
    Dim tm As Double
    Dim j As Integer
    If bloq Then
        tm = Timer
        j = 0
        Do While j = 0 And Timer < (tm + 20)
            Cn.Execute ("insert into bloqueo_alta (tabla) values ('" & Tabla & "')"), j
        Loop
        If j = 0 Then
            MsgBox "Otro usuario está ocupando la tabla, aguarde un instante"
            Bloquea = False
        Else
            Bloquea = True
        End If
    Else
        Cn.Execute ("delete from bloqueo_alta where tabla='" & Tabla & "'"), j
        Bloquea = (j > 0)
    End If
End Function
Public Function BloqueaMod(Tabla As String, bloq As Boolean, registro As Double) As Boolean
    On Error Resume Next
    Dim tm As Double
    Dim j As Integer
    If bloq Then
        tm = Timer
        j = 0
        Do While j = 0 And Timer < (tm + 20)
            Cn.Execute ("insert into bloqueo_modificacion (tabla,idregistro) values ('" & Tabla & "') "), j
        Loop
        If j = 0 Then
            MsgBox "Otro usuario está ocupando la tabla, aguarde un instante"
            BloqueaMod = False
        Else
            BloqueaMod = True
        End If
    Else
        Cn.Execute ("delete from bloqueo_alta where tabla='" & Tabla & "'"), j
        BloqueaMod = (j > 0)
    End If
End Function



'---------------------------------------------------------------------
' EncryptString
' Modificado por Harvey T.
'---------------------------------------------------------------------
Public Function EncryptString( _
    UserKey As String, text As String, action As Byte _
    ) As String
    Const Encrypt As Byte = 1
    Const DECRYPT As Byte = 2
    Dim UserKeyX As String
    Dim Temp     As Integer
    Dim Times    As Integer
    Dim I        As Integer
    Dim j        As Integer
    Dim n        As Integer
    Dim rtn      As String
    
    '//Get UserKey characters
    n = Len(UserKey)
    ReDim UserKeyASCIIS(1 To n)
    For I = 1 To n
        UserKeyASCIIS(I) = Asc(Mid$(UserKey, I, 1))
    Next
        
    '//Get Text characters
    ReDim TextASCIIS(Len(text)) As Integer
    For I = 1 To Len(text)
        TextASCIIS(I) = Asc(Mid$(text, I, 1))
    Next
    
    '//Encryption/Decryption
    If action = Encrypt Then
       For I = 1 To Len(text)
           j = IIf(j + 1 >= n, 1, j + 1)
           Temp = TextASCIIS(I) + UserKeyASCIIS(j)
           If Temp > 255 Then
              Temp = Temp - 255
           End If
           rtn = rtn + Chr$(Temp)
       Next
    ElseIf action = DECRYPT Then
       For I = 1 To Len(text)
           j = IIf(j + 1 >= n, 1, j + 1)
           Temp = TextASCIIS(I) - UserKeyASCIIS(j)
           If Temp < 0 Then
              Temp = Temp + 255
           End If
           rtn = rtn + Chr$(Temp)
       Next
    End If
    
    '//Return
    EncryptString = rtn
End Function

Public Sub KillProcess(ByVal processName As String)
On Error GoTo ErrHandler
Dim oWMI
Dim ret
Dim sService
Dim oWMIServices
Dim oWMIService
Dim oServices
Dim oService
Dim servicename
Set oWMI = GetObject("winmgmts:")
Set oServices = oWMI.InstancesOf("win32_process")
For Each oService In oServices

servicename = LCase(Trim(CStr(oService.Name) & ""))

If InStr(1, servicename, LCase(processName), vbTextCompare) > 0 Then
ret = oService.Terminate
End If

Next

Set oServices = Nothing
Set oWMI = Nothing

ErrHandler:
Err.Clear
End Sub

Public Sub GenerarExcel()
        
        Dim xlApp As New Excel.Application
        Dim Linea As Double
        
        Set xlApp = New Excel.Application
        xlApp.Visible = False
        xlApp.Workbooks.Add
        
        Linea = 1
        On Error GoTo 0
        xlApp.Cells.Range("a" & Linea & ":d" & Linea).font.color = &HC0&
        xlApp.Cells.Range("a" & Linea & ":d" & Linea).font.Size = 12
        xlApp.Cells.Range("a" & Linea & ":d" & Linea).font.Bold = True
        xlApp.Cells.Range("a" & Linea & ":d" & Linea).font.Name = "Tahoma"
        xlApp.Range("a" & Linea) = "INFORME ALD POR ENTREGA"

        xlApp.Range("A1:B1").Select
        With xlApp.Selection
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlBottom
            .WrapText = False
            .orientation = 0
            .AddIndent = False
            .IndentLevel = 0
            .ShrinkToFit = False
            .ReadingOrder = xlContext
            .MergeCells = False
        End With

        Linea = Linea + 2
        
        xlApp.Range("a" & Linea) = "Entrega:"
        xlApp.Range("b" & Linea) = Entrega
        
        Linea = Linea + 1
        
        xlApp.Range("a" & Linea) = "Clave:"
        xlApp.Range("B" & Linea).NumberFormat = "@"
        xlApp.Range("b" & Linea) = Clave
        
        Linea = Linea + 1
        
        xlApp.Range("a" & Linea) = "Tipo:"
        xlApp.Range("b" & Linea) = Tipo

        Linea = Linea + 1
        
        xlApp.Range("a" & Linea) = "Fecha de Envio:"
        xlApp.Range("b" & Linea).NumberFormat = "@"
        xlApp.Range("b" & Linea) = FechaEnvio

        Linea = Linea + 1
        

        xlApp.Range("a" & Linea) = "Fecha de Realización:"
        xlApp.Range("b" & Linea) = FechaRealizacion

        
        Linea = Linea + 3
        
        xlApp.Range("a" & Linea) = "Número de imagenes de las facturas Rechazadas:"
        xlApp.Range("b" & Linea) = ImaFacRech

        Linea = Linea + 2
        
        xlApp.Range("a" & Linea) = "Imagenes Asociadas a Facturas:"
        xlApp.Range("b" & Linea) = FacRev

        Linea = Linea + 1
        
        xlApp.Range("a" & Linea) = "Imagenes sin asociar a Facturas:"
        xlApp.Range("b" & Linea) = FacInc
        
        Linea = Linea + 1
        
        
        xlApp.Range("a" & Linea) = "Imagenes Trasladadas a otro envio:"
        xlApp.Range("b" & Linea) = FacTras
        
        Linea = Linea + 1
        
        xlApp.Range("a" & Linea) = "Portada:"
        xlApp.Range("b" & Linea) = 1
        
        Linea = Linea + 1
        
        xlApp.Range("a" & Linea) = "Número de imagenes por Entrega:"
        xlApp.Range("b" & Linea) = FacIndexadas


        Linea = Linea + 3
        
        xlApp.Range("a" & Linea) = "Total Facturas Rechazadas:"
        xlApp.Range("b" & Linea) = FacRech
        
        Linea = Linea + 1
        
        xlApp.Range("a" & Linea) = "Total Facturas Indexadas sin Rechazo:"
        xlApp.Range("b" & Linea) = TotFac

        Linea = Linea + 1
        
        xlApp.Range("a" & Linea) = "Total Facturas:"
        xlApp.Range("b" & Linea) = TotFac + FacRech
    

        xlApp.Range("A1:B1").Select
        With xlApp.Selection
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlBottom
            .WrapText = False
            .orientation = 0
            .AddIndent = False
            .IndentLevel = 0
            .ShrinkToFit = False
            .ReadingOrder = xlContext
            .MergeCells = False
        End With
        xlApp.Selection.Merge
        With xlApp.Selection.font
            .Name = "Tahoma"
            .Size = 14
            .Strikethrough = False
            .Superscript = False
            .Subscript = False
            .OutlineFont = False
            .Shadow = False
            .Underline = xlUnderlineStyleNone
            .ColorIndex = xlAutomatic
        End With
        xlApp.Selection.font.Bold = True
        xlApp.Selection.font.ColorIndex = 5
        xlApp.Range("A3:B7").Select
        xlApp.Selection.Borders(xlDiagonalDown).LineStyle = xlNone
        xlApp.Selection.Borders(xlDiagonalUp).LineStyle = xlNone
        With xlApp.Selection.Borders(xlEdgeLeft)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeTop)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeRight)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideVertical)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideHorizontal)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        xlApp.Selection.Borders(xlDiagonalDown).LineStyle = xlNone
        xlApp.Selection.Borders(xlDiagonalUp).LineStyle = xlNone
        With xlApp.Selection.Borders(xlEdgeLeft)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeTop)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeRight)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideVertical)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideHorizontal)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        xlApp.Range("B3:B7").Select
        With xlApp.Selection
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlBottom
            .WrapText = False
            .orientation = 0
            .AddIndent = False
            .IndentLevel = 0
            .ShrinkToFit = False
            .ReadingOrder = xlContext
            .MergeCells = False
        End With
        xlApp.Range("A10:B10").Select
        xlApp.Selection.Borders(xlDiagonalDown).LineStyle = xlNone
        xlApp.Selection.Borders(xlDiagonalUp).LineStyle = xlNone
        With xlApp.Selection.Borders(xlEdgeLeft)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeTop)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeRight)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideVertical)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        On Error Resume Next
        With xlApp.Selection.Borders(xlInsideHorizontal)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        xlApp.Selection.Borders(xlDiagonalDown).LineStyle = xlNone
        xlApp.Selection.Borders(xlDiagonalUp).LineStyle = xlNone
        With xlApp.Selection.Borders(xlEdgeLeft)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeTop)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeRight)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideVertical)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        xlApp.Range("A12:B16").Select
        xlApp.Selection.Borders(xlDiagonalDown).LineStyle = xlNone
        xlApp.Selection.Borders(xlDiagonalUp).LineStyle = xlNone
        With xlApp.Selection.Borders(xlEdgeLeft)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeTop)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeRight)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideVertical)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideHorizontal)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        xlApp.Selection.Borders(xlDiagonalDown).LineStyle = xlNone
        xlApp.Selection.Borders(xlDiagonalUp).LineStyle = xlNone
        With xlApp.Selection.Borders(xlEdgeLeft)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeTop)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeRight)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideVertical)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideHorizontal)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        xlApp.Range("A16:B16").Select
        xlApp.Selection.Borders(xlDiagonalDown).LineStyle = xlNone
        xlApp.Selection.Borders(xlDiagonalUp).LineStyle = xlNone
        With xlApp.Selection.Borders(xlEdgeLeft)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeTop)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeRight)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideVertical)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Interior
            .ColorIndex = 15
            .Pattern = xlSolid
        End With
        xlApp.Range("A19:B21").Select
        xlApp.Selection.Borders(xlDiagonalDown).LineStyle = xlNone
        xlApp.Selection.Borders(xlDiagonalUp).LineStyle = xlNone
        With xlApp.Selection.Borders(xlEdgeLeft)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeTop)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeRight)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideVertical)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideHorizontal)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        xlApp.Selection.Borders(xlDiagonalDown).LineStyle = xlNone
        xlApp.Selection.Borders(xlDiagonalUp).LineStyle = xlNone
        With xlApp.Selection.Borders(xlEdgeLeft)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeTop)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeRight)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideVertical)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideHorizontal)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        xlApp.Range("A21:B21").Select
        xlApp.Selection.Borders(xlDiagonalDown).LineStyle = xlNone
        xlApp.Selection.Borders(xlDiagonalUp).LineStyle = xlNone
        With xlApp.Selection.Borders(xlEdgeLeft)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeTop)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeRight)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideVertical)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Interior
            .ColorIndex = 15
            .Pattern = xlSolid
        End With
        xlApp.Range("A3:A21").Select
        xlApp.Selection.font.Bold = True
        xlApp.Cells.Select
        xlApp.Cells.EntireColumn.AutoFit



   On Error GoTo 0
   'RutaExcel = "Q:\PROYECTOS\0362_ALD_FACTURAS_SINIESTROS_INDEX\EXPORTACIONES_SINIESTROS\ENTREGA_675_NO\"
   xlApp.Application.ActiveWorkbook.SaveCopyAs RutaExcel & Clave & ".xls"
   'xlApp.Application.ActiveWorkbook.SaveAs filename:=RutaExcel & Clave & ".xls", FileFormat:=xlNormal
     
     Set xlApp = Nothing
     KillProcess ("EXCEL.exe")
End Sub


Public Sub GenerarExcelSemanal()

        Dim Rs As New ADODB.Recordset
        Dim Rs2 As New ADODB.Recordset
        Dim FechaInicio As String
        Dim FechaFin As String
        Dim xlApp As New Excel.Application
        Dim Linea As Double
        Dim Rech As Double
        Dim I As Double
        Dim Sinies As Double
        Dim Mante As Double
        
        Set xlApp = New Excel.Application
        xlApp.Visible = False
        xlApp.Workbooks.Add

        Linea = 1
        On Error GoTo 0
        xlApp.Cells.Range("a" & Linea & ":d" & Linea).font.color = &HC0&
        xlApp.Cells.Range("a" & Linea & ":d" & Linea).font.Size = 12
        xlApp.Cells.Range("a" & Linea & ":d" & Linea).font.Bold = True
        xlApp.Cells.Range("a" & Linea & ":d" & Linea).font.Name = "Tahoma"
        On Error Resume Next
        Cn.Execute "drop table pp" & IdUsuActivo
        On Error GoTo 0
        Cn.Execute "select min(fecha_indexacion) as min ,max(fecha_indexacion) as max into pp" & IdUsuActivo & " from facturas_mantenimiento where infsem='n'"
        Rs.Open "select min(fecha_indexacion) as min ,max(fecha_indexacion) as max  from facturas_SINIESTRO where infsem='n'", Cn, 3, 1
            Cn.Execute "insert into pp" & IdUsuActivo & " (min,max) values ('" & Rs!Min & "','" & Rs!Max & "')"
        Rs.Close
        Rs.Open "select min(min),max(max)  from pp" & IdUsuActivo, Cn, 3, 1
            FechaInicio = Mid(Rs(0), 1, 10)
            FechaFin = Mid(Rs(1), 1, 10)
            xlApp.Range("a" & Linea) = "INFORME SEMANAL ALD " & Mid(Rs(0), 1, 10) & " - " & Mid(Rs(1), 1, 10)
        Rs.Close

        xlApp.Range("A1:B1").Select
        With xlApp.Selection
            .HorizontalAlignment = xlCenter
        End With
        xlApp.Selection.Merge
        
        Linea = Linea + 2
        
        xlApp.Range("a" & Linea) = "Entregas:"
        xlApp.Range("b" & Linea) = Entregas
        
        xlApp.Range("A" & Linea & ":B" & Linea).Select
        xlApp.Selection.Borders(xlDiagonalDown).LineStyle = xlNone
        xlApp.Selection.Borders(xlDiagonalUp).LineStyle = xlNone
        With xlApp.Selection.Borders(xlEdgeLeft)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeTop)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeRight)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideVertical)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideHorizontal)
            '.LineStyle = xlContinuous
            .Weight = xlThin
            '.ColorIndex = xlAutomatic
        End With
        xlApp.Selection.Borders(xlDiagonalDown).LineStyle = xlNone
        xlApp.Selection.Borders(xlDiagonalUp).LineStyle = xlNone
        With xlApp.Selection.Borders(xlEdgeLeft)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeTop)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeRight)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideVertical)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        xlApp.Range("A" & Linea).Select
        xlApp.Selection.font.Bold = True
        
        Linea = Linea + 1

        xlApp.Range("A" & Linea).Select
        xlApp.Selection.font.Bold = True
        xlApp.Range("a" & Linea) = "Claves:"
        Rs.Open "SELECT CLAVE,fecha_envio FROM FACTURAS_MANTENIMIENTO WHERE  (INFSEM = 'N')" & _
                     "AND EXPORTADO='S' group by clave,fecha_envio", Cn, 3, 1
        Do While Not Rs.EOF
            xlApp.Range("b" & Linea) = Rs!Clave
            xlApp.Range("B" & Linea).Select
            xlApp.Selection.Borders(xlDiagonalDown).LineStyle = xlNone
            xlApp.Selection.Borders(xlDiagonalUp).LineStyle = xlNone
            With xlApp.Selection.Borders(xlEdgeLeft)
                .LineStyle = xlContinuous
                .Weight = xlThin
                .ColorIndex = xlAutomatic
            End With
            With xlApp.Selection.Borders(xlEdgeTop)
                .LineStyle = xlContinuous
                .Weight = xlThin
                .ColorIndex = xlAutomatic
            End With
            With xlApp.Selection.Borders(xlEdgeBottom)
                .LineStyle = xlContinuous
                .Weight = xlThin
                .ColorIndex = xlAutomatic
            End With
            With xlApp.Selection.Borders(xlEdgeRight)
                .LineStyle = xlContinuous
                .Weight = xlThin
                .ColorIndex = xlAutomatic
            End With
            With xlApp.Selection.Borders(xlInsideVertical)
                .Weight = xlThin
            End With
            With xlApp.Selection.Borders(xlInsideHorizontal)
                .Weight = xlThin
            End With
            Linea = Linea + 1
            Rs.MoveNext
        Loop
        Rs.Close
                
        Rs.Open "SELECT CLAVE,fecha_envio FROM FACTURAS_SINIESTRO WHERE  (INFSEM = 'N')" & _
                     "AND EXPORTADO='S' group by clave,fecha_envio", Cn, 3, 1
        Do While Not Rs.EOF
            xlApp.Range("b" & Linea) = Rs!Clave
            xlApp.Range("B" & Linea).Select
            xlApp.Selection.Borders(xlDiagonalDown).LineStyle = xlNone
            xlApp.Selection.Borders(xlDiagonalUp).LineStyle = xlNone
            With xlApp.Selection.Borders(xlEdgeLeft)
                .LineStyle = xlContinuous
                .Weight = xlThin
                .ColorIndex = xlAutomatic
            End With
            With xlApp.Selection.Borders(xlEdgeTop)
                .LineStyle = xlContinuous
                .Weight = xlThin
                .ColorIndex = xlAutomatic
            End With
            With xlApp.Selection.Borders(xlEdgeBottom)
                .LineStyle = xlContinuous
                .Weight = xlThin
                .ColorIndex = xlAutomatic
            End With
            With xlApp.Selection.Borders(xlEdgeRight)
                .LineStyle = xlContinuous
                .Weight = xlThin
                .ColorIndex = xlAutomatic
            End With
            With xlApp.Selection.Borders(xlInsideVertical)
                .Weight = xlThin
            End With
            With xlApp.Selection.Borders(xlInsideHorizontal)
                .Weight = xlThin
            End With
            Linea = Linea + 1
            Rs.MoveNext
        Loop
        Rs.Close
                
        xlApp.Range("A4" & ":B" & Linea).Select
        xlApp.Selection.Borders(xlDiagonalDown).LineStyle = xlNone
        xlApp.Selection.Borders(xlDiagonalUp).LineStyle = xlNone
        With xlApp.Selection.Borders(xlEdgeLeft)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeTop)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeRight)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        xlApp.Selection.Borders(xlInsideVertical).LineStyle = xlNone
        xlApp.Selection.Borders(xlInsideHorizontal).LineStyle = xlNone
        
        I = Linea
        
        xlApp.Range("A" & Linea).Select
        xlApp.Selection.font.Bold = True
        xlApp.Range("a" & Linea) = "Tipos de Facturas:"
        
        Linea = Linea + 1
        
        xlApp.Range("A" & Linea).Select
        xlApp.Selection.font.Bold = True
        xlApp.Range("a" & Linea) = "     Mantenimiento:"
        xlApp.Range("b" & Linea) = Mantenimiento

        Linea = Linea + 1

        xlApp.Range("A" & Linea).Select
        xlApp.Selection.font.Bold = True
        xlApp.Range("a" & Linea) = "     Siniestro:"
        xlApp.Range("b" & Linea) = Siniestros

        xlApp.Range("A" & I & ":B" & Linea).Select
        xlApp.Selection.Borders(xlDiagonalDown).LineStyle = xlNone
        xlApp.Selection.Borders(xlDiagonalUp).LineStyle = xlNone
        With xlApp.Selection.Borders(xlEdgeLeft)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeTop)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeRight)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideVertical)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideHorizontal)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        xlApp.Selection.Borders(xlDiagonalDown).LineStyle = xlNone
        xlApp.Selection.Borders(xlDiagonalUp).LineStyle = xlNone
        With xlApp.Selection.Borders(xlEdgeLeft)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeTop)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeRight)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideVertical)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideHorizontal)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        I = Linea


        Linea = Linea + 1

        
        xlApp.Range("A" & Linea).Select
        xlApp.Selection.font.Bold = True
        xlApp.Range("a" & Linea) = "Número de Envios:"
        xlApp.Range("b" & Linea) = Claves
        xlApp.Range("A" & Linea & ":B" & Linea).Select
        xlApp.Selection.Borders(xlDiagonalDown).LineStyle = xlNone
        xlApp.Selection.Borders(xlDiagonalUp).LineStyle = xlNone
        With xlApp.Selection.Borders(xlEdgeLeft)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeTop)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeRight)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideVertical)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideHorizontal)
'            .LineStyle = xlContinuous
            .Weight = xlThin
'            .ColorIndex = xlAutomatic
        End With
        xlApp.Selection.Borders(xlDiagonalDown).LineStyle = xlNone
        xlApp.Selection.Borders(xlDiagonalUp).LineStyle = xlNone
        With xlApp.Selection.Borders(xlEdgeLeft)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeTop)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeRight)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideVertical)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideHorizontal)
'            .LineStyle = xlContinuous
            .Weight = xlThin
'            .ColorIndex = xlAutomatic
        End With
        I = Linea

        Linea = Linea + 1

        xlApp.Range("A" & Linea).Select
        xlApp.Selection.font.Bold = True
        
        xlApp.Range("a" & Linea) = "Media Fecha de Realización:"
        xlApp.Range("b" & Linea).NumberFormat = "#,##0.00"
        xlApp.Range("b" & Linea) = MediaClave
        xlApp.Range("A" & Linea & ":B" & Linea).Select
        xlApp.Selection.Borders(xlDiagonalDown).LineStyle = xlNone
        xlApp.Selection.Borders(xlDiagonalUp).LineStyle = xlNone
        With xlApp.Selection.Borders(xlEdgeLeft)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeTop)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeRight)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideVertical)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideHorizontal)
'            .LineStyle = xlContinuous
            .Weight = xlThin
'            .ColorIndex = xlAutomatic
        End With
        xlApp.Selection.Borders(xlDiagonalDown).LineStyle = xlNone
        xlApp.Selection.Borders(xlDiagonalUp).LineStyle = xlNone
        With xlApp.Selection.Borders(xlEdgeLeft)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeTop)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeRight)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideVertical)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideHorizontal)
'            .LineStyle = xlContinuous
            .Weight = xlThin
'            .ColorIndex = xlAutomatic
        End With
        
        
        Linea = Linea + 2
        I = Linea

        
        xlApp.Range("A" & Linea).Select
        xlApp.Selection.font.Bold = True
        xlApp.Range("a" & Linea) = "Imagenes Asociadas a Facturas:"
        xlApp.Range("b" & Linea) = FacRev
        
        Linea = Linea + 1
        
'        FacRech
        
        xlApp.Range("A" & Linea).Select
        xlApp.Selection.font.Bold = True
        xlApp.Range("a" & Linea) = "Imagenes Asociadas a Facturas Rechazadas:"
        xlApp.Range("b" & Linea) = FacRech
        
        Linea = Linea + 1
        
        xlApp.Range("A" & Linea).Select
        xlApp.Selection.font.Bold = True
        xlApp.Range("a" & Linea) = "Imagenes sin asociar a Facturas:"
        xlApp.Range("b" & Linea) = FacInc

        Linea = Linea + 1
        
        xlApp.Range("A" & Linea).Select
        xlApp.Selection.font.Bold = True
        xlApp.Range("a" & Linea) = "Imagenes Trasladadas a otro envio:"
        xlApp.Range("b" & Linea) = FacTras - Claves
        
        Linea = Linea + 1
        
        xlApp.Range("A" & Linea).Select
        xlApp.Selection.font.Bold = True
        xlApp.Range("a" & Linea) = "Portadas:"
        xlApp.Range("b" & Linea) = Claves
        
        Linea = Linea + 1

        xlApp.Range("A" & Linea).Select
        xlApp.Selection.font.Bold = True
        xlApp.Range("a" & Linea) = "Número de Total de Imagenes:"
        xlApp.Range("b" & Linea) = FacIndexadas

        'recuadramos
        On Error Resume Next
        xlApp.Range("A" & I & ":B" & Linea).Select
        xlApp.Selection.Borders(xlDiagonalDown).LineStyle = xlNone
        xlApp.Selection.Borders(xlDiagonalUp).LineStyle = xlNone
        With xlApp.Selection.Borders(xlEdgeLeft)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeTop)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeRight)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideVertical)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideHorizontal)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        xlApp.Selection.Borders(xlDiagonalDown).LineStyle = xlNone
        xlApp.Selection.Borders(xlDiagonalUp).LineStyle = xlNone
        With xlApp.Selection.Borders(xlEdgeLeft)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeTop)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeRight)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideVertical)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideHorizontal)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With


        Linea = Linea + 2
        I = Linea
        
        xlApp.Range("A" & Linea).Select
        xlApp.Selection.font.Bold = True
        xlApp.Range("a" & Linea) = "Total Facuras Indexadas:"
        xlApp.Range("b" & Linea) = TotFac + TotFacRECH

        xlApp.Range("A" & Linea & ":B" & Linea).Select
        xlApp.Selection.Borders(xlDiagonalDown).LineStyle = xlNone
        xlApp.Selection.Borders(xlDiagonalUp).LineStyle = xlNone
        With xlApp.Selection.Borders(xlEdgeLeft)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeTop)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeRight)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideVertical)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideHorizontal)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        xlApp.Selection.Borders(xlDiagonalDown).LineStyle = xlNone
        xlApp.Selection.Borders(xlDiagonalUp).LineStyle = xlNone
        With xlApp.Selection.Borders(xlEdgeLeft)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeTop)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeRight)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideVertical)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideHorizontal)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With

        Linea = Linea + 2

        'combinar celdas
        xlApp.Range("A" & Linea).Select
        xlApp.Selection.font.Bold = True
        xlApp.Range("a" & Linea) = "Facturas Rechazadas:"
        xlApp.Range("A" & Linea & ":B" & Linea).Select
        With xlApp.Selection
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlBottom
            .WrapText = False
            .orientation = 0
            .AddIndent = False
            .IndentLevel = 0
            .ShrinkToFit = False
            .ReadingOrder = xlContext
            .MergeCells = False
        End With
        xlApp.Selection.Merge
        xlApp.Selection.Borders(xlDiagonalDown).LineStyle = xlNone
        xlApp.Selection.Borders(xlDiagonalUp).LineStyle = xlNone
        With xlApp.Selection.Borders(xlEdgeLeft)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeTop)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeRight)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        xlApp.Selection.Borders(xlInsideVertical).LineStyle = xlNone
        With xlApp.Selection.Interior
            .ColorIndex = 40
            .Pattern = xlSolid
        End With
        
        
        Linea = Linea + 1
        I = Linea
        
        xlApp.Range("A" & Linea).Select
        xlApp.Selection.font.Bold = True
        xlApp.Range("a" & Linea) = "Motivos rechazo Facturas de Mantenimiento:"
        xlApp.Range("A" & Linea & ":B" & Linea).Select
        With xlApp.Selection
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlBottom
            .WrapText = False
            .orientation = 0
            .AddIndent = False
            .IndentLevel = 0
            .ShrinkToFit = False
            .ReadingOrder = xlContext
            .MergeCells = False
        End With
        xlApp.Selection.Merge
        xlApp.Selection.Borders(xlDiagonalDown).LineStyle = xlNone
        xlApp.Selection.Borders(xlDiagonalUp).LineStyle = xlNone
        With xlApp.Selection.Borders(xlEdgeLeft)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeTop)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeRight)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        xlApp.Selection.Borders(xlInsideVertical).LineStyle = xlNone
        With xlApp.Selection.Interior
            .ColorIndex = 36
            .Pattern = xlSolid
        End With
        
        Linea = Linea + 1
        I = Linea
        
        Dim Sql As String
        'Sql = "SELECT     COUNT(FACTURAS_RECHAZADAS.IDMOTIVO) AS cantidad, MOTIVOS.DESCRIPCION" & _
                " FROM         FACTURAS_MANTENIMIENTO INNER JOIN" & _
                " FACTURAS_RECHAZADAS ON FACTURAS_MANTENIMIENTO.IDFACTURA = FACTURAS_RECHAZADAS.IDFACTURA INNER JOIN" & _
                " MOTIVOS ON FACTURAS_RECHAZADAS.IDMOTIVO = MOTIVOS.IDMOTIVO" & _
                " WHERE     (FACTURAS_MANTENIMIENTO.FECHA_INDEXACION >= '" & FechaInicio & "')" & _
                " AND (FACTURAS_MANTENIMIENTO.FECHA_INDEXACION <= '" & FechaFin & "') AND FACTURAS_RECHAZADAS.TIPO='MANTENIMIENTO'" & _
                " GROUP BY FACTURAS_RECHAZADAS.IDMOTIVO, MOTIVOS.DESCRIPCION" & _
                " ORDER BY cantidad DESC"
        Sql = "SELECT     COUNT(FACTURAS_RECHAZADAS.IDMOTIVO) AS cantidad, MOTIVOS.DESCRIPCION" & _
                " FROM         FACTURAS_MANTENIMIENTO INNER JOIN" & _
                " FACTURAS_RECHAZADAS ON FACTURAS_MANTENIMIENTO.IDFACTURA = FACTURAS_RECHAZADAS.IDFACTURA INNER JOIN" & _
                " MOTIVOS ON FACTURAS_RECHAZADAS.IDMOTIVO = MOTIVOS.IDMOTIVO"
        Sql = Sql & " WHERE " & SqlWhere & " and facturas_rechazadas.tipo='mantenimiento'  GROUP BY MOTIVOS.DESCRIPCION ORDER BY cantidad DESC"
                
                

                
        Rs.Open Sql, Cn, 3, 1
        Do While Not Rs.EOF
            xlApp.Range("a" & Linea) = Rs(1)
            xlApp.Range("b" & Linea) = Rs(0)
            
            xlApp.Range("A" & Linea & ":B" & Linea).Select
            xlApp.Selection.Borders(xlDiagonalDown).LineStyle = xlNone
            xlApp.Selection.Borders(xlDiagonalUp).LineStyle = xlNone
            With xlApp.Selection.Borders(xlEdgeLeft)
                .LineStyle = xlContinuous
                .Weight = xlThin
                .ColorIndex = xlAutomatic
            End With
            With xlApp.Selection.Borders(xlEdgeTop)
                .LineStyle = xlContinuous
                .Weight = xlThin
                .ColorIndex = xlAutomatic
            End With
            With xlApp.Selection.Borders(xlEdgeBottom)
                .LineStyle = xlContinuous
                .Weight = xlThin
                .ColorIndex = xlAutomatic
            End With
            With xlApp.Selection.Borders(xlEdgeRight)
                .LineStyle = xlContinuous
                .Weight = xlThin
                .ColorIndex = xlAutomatic
            End With
            With xlApp.Selection.Borders(xlInsideVertical)
                .LineStyle = xlContinuous
                .Weight = xlThin
                .ColorIndex = xlAutomatic
            End With
            With xlApp.Selection.Borders(xlInsideHorizontal)
                .LineStyle = xlContinuous
                .Weight = xlThin
                .ColorIndex = xlAutomatic
            End With
            Linea = Linea + 1
            Rs.MoveNext
        Loop
                
        
        xlApp.Range("A" & I & ":B" & Linea).Select
        xlApp.Selection.Borders(xlDiagonalDown).LineStyle = xlNone
        xlApp.Selection.Borders(xlDiagonalUp).LineStyle = xlNone
        With xlApp.Selection.Borders(xlEdgeLeft)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeTop)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeRight)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideVertical)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideHorizontal)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        xlApp.Selection.Borders(xlDiagonalDown).LineStyle = xlNone
        xlApp.Selection.Borders(xlDiagonalUp).LineStyle = xlNone
        With xlApp.Selection.Borders(xlEdgeLeft)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeTop)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeRight)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideVertical)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideHorizontal)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        I = Linea
        Rs.Close
        
        'TOTAL FACTURAs MANTENIMIENTO
        'Sql = "SELECT     COUNT(*)" & _
                " FROM         FACTURAS_MANTENIMIENTO" & _
                " WHERE    RECHAZADA='S' and (FACTURAS_MANTENIMIENTO.FECHA_INDEXACION >= '" & FechaInicio & "')" & _
                " AND (FACTURAS_MANTENIMIENTO.FECHA_INDEXACION <= '" & FechaFin & "')"
        Sql = "SELECT     COUNT(*)" & _
                " FROM         FACTURAS_MANTENIMIENTO"
        Sql = Sql & " WHERE (" & SqlWhere & ") AND RECHAZADA='S'"
        
        Rs.Open Sql, Cn, 3, 1
            xlApp.Range("A" & Linea).Select
            xlApp.Selection.font.Bold = True
            xlApp.Range("a" & Linea) = "Total Facturas Rechazadas Mantenimiento:"
            xlApp.Range("b" & Linea) = Rs(0)
            Mante = Rs(0)
        Rs.Close
        
        xlApp.Range("A" & Linea & ":B" & Linea).Select
        xlApp.Selection.Borders(xlDiagonalDown).LineStyle = xlNone
        xlApp.Selection.Borders(xlDiagonalUp).LineStyle = xlNone
        With xlApp.Selection.Borders(xlEdgeLeft)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeTop)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeRight)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideVertical)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideHorizontal)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        xlApp.Selection.Borders(xlDiagonalDown).LineStyle = xlNone
        xlApp.Selection.Borders(xlDiagonalUp).LineStyle = xlNone
        With xlApp.Selection.Borders(xlEdgeLeft)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeTop)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeRight)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideVertical)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Interior
            .ColorIndex = 35
            .Pattern = xlSolid
        End With
        
        Linea = Linea + 1
        
        xlApp.Range("A" & Linea).Select
        xlApp.Selection.font.Bold = True
        xlApp.Range("a" & Linea) = "Motivos rechazo Facturas de Siniestro:"
        
        xlApp.Range("A" & Linea & ":B" & Linea).Select
        With xlApp.Selection
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlBottom
            .WrapText = False
            .orientation = 0
            .AddIndent = False
            .IndentLevel = 0
            .ShrinkToFit = False
            .ReadingOrder = xlContext
            .MergeCells = False
        End With
        xlApp.Selection.Merge
        xlApp.Selection.Borders(xlDiagonalDown).LineStyle = xlNone
        xlApp.Selection.Borders(xlDiagonalUp).LineStyle = xlNone
        With xlApp.Selection.Borders(xlEdgeLeft)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeTop)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeRight)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        xlApp.Selection.Borders(xlInsideVertical).LineStyle = xlNone
        With xlApp.Selection.Interior
            .ColorIndex = 36
            .Pattern = xlSolid
        End With
        
        Linea = Linea + 1
        I = Linea
        'Sql = "SELECT     COUNT(FACTURAS_RECHAZADAS.IDMOTIVO) AS cantidad, MOTIVOS.DESCRIPCION" & _
                " FROM         FACTURAS_SINIESTRO INNER JOIN" & _
                " FACTURAS_RECHAZADAS ON FACTURAS_SINIESTRO.IDFACTURA = FACTURAS_RECHAZADAS.IDFACTURA INNER JOIN" & _
                " MOTIVOS ON FACTURAS_RECHAZADAS.IDMOTIVO = MOTIVOS.IDMOTIVO" & _
                " WHERE     (FACTURAS_SINIESTRO.FECHA_INDEXACION >= '" & FechaInicio & "')" & _
                " AND (FACTURAS_SINIESTRO.FECHA_INDEXACION <= '" & FechaFin & "') AND FACTURAS_RECHAZADAS.TIPO='SINIESTRO'" & _
                " GROUP BY FACTURAS_RECHAZADAS.IDMOTIVO, MOTIVOS.DESCRIPCION" & _
                " ORDER BY cantidad DESC"
        Sql = "SELECT     COUNT(FACTURAS_RECHAZADAS.IDMOTIVO) AS cantidad, MOTIVOS.DESCRIPCION" & _
                " FROM         FACTURAS_SINIESTRO INNER JOIN" & _
                " FACTURAS_RECHAZADAS ON FACTURAS_SINIESTRO.IDFACTURA = FACTURAS_RECHAZADAS.IDFACTURA INNER JOIN" & _
                " MOTIVOS ON FACTURAS_RECHAZADAS.IDMOTIVO = MOTIVOS.IDMOTIVO"
        Sql = Sql & " WHERE (" & SqlWhere & ") and facturas_rechazadas.tipo='siniestro' GROUP BY MOTIVOS.DESCRIPCION ORDER BY cantidad DESC"

        Rs.Open Sql, Cn, 3, 1
        Do While Not Rs.EOF
            xlApp.Range("a" & Linea) = Rs(1)
            xlApp.Range("b" & Linea) = Rs(0)
            
            xlApp.Range("A" & Linea & ":B" & Linea).Select
            xlApp.Selection.Borders(xlDiagonalDown).LineStyle = xlNone
            xlApp.Selection.Borders(xlDiagonalUp).LineStyle = xlNone
            With xlApp.Selection.Borders(xlEdgeLeft)
                .LineStyle = xlContinuous
                .Weight = xlThin
                .ColorIndex = xlAutomatic
            End With
            With xlApp.Selection.Borders(xlEdgeTop)
                .LineStyle = xlContinuous
                .Weight = xlThin
                .ColorIndex = xlAutomatic
            End With
            With xlApp.Selection.Borders(xlEdgeBottom)
                .LineStyle = xlContinuous
                .Weight = xlThin
                .ColorIndex = xlAutomatic
            End With
            With xlApp.Selection.Borders(xlEdgeRight)
                .LineStyle = xlContinuous
                .Weight = xlThin
                .ColorIndex = xlAutomatic
            End With
            With xlApp.Selection.Borders(xlInsideVertical)
                .LineStyle = xlContinuous
                .Weight = xlThin
                .ColorIndex = xlAutomatic
            End With
            With xlApp.Selection.Borders(xlInsideHorizontal)
                .LineStyle = xlContinuous
                .Weight = xlThin
                .ColorIndex = xlAutomatic
            End With
            
            Linea = Linea + 1
            Rs.MoveNext
        Loop
        
        xlApp.Range("A" & I & ":B" & Linea).Select
        xlApp.Selection.Borders(xlDiagonalDown).LineStyle = xlNone
        xlApp.Selection.Borders(xlDiagonalUp).LineStyle = xlNone
        With xlApp.Selection.Borders(xlEdgeLeft)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeTop)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeRight)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideVertical)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideHorizontal)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        xlApp.Selection.Borders(xlDiagonalDown).LineStyle = xlNone
        xlApp.Selection.Borders(xlDiagonalUp).LineStyle = xlNone
        With xlApp.Selection.Borders(xlEdgeLeft)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeTop)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeRight)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideVertical)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideHorizontal)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        Rs.Close
        
        'Linea = Linea + 1
        'Sql = "SELECT     COUNT(*)" & _
                " FROM         FACTURAS_siniestro" & _
                " WHERE    RECHAZADA='S' and (FACTURAS_sinIestro.FECHA_INDEXACION >= '" & FechaInicio & "')" & _
                " AND (FACTURAS_siniestro.FECHA_INDEXACION <= '" & FechaFin & "')"
        Sql = "SELECT     COUNT(*)" & _
                " FROM         FACTURAS_SINIESTRO"
        Sql = Sql & " WHERE (" & SqlWhere & ") AND RECHAZADA='S'"

        
        Rs.Open Sql, Cn, 3, 1
            xlApp.Range("A" & Linea).Select
            xlApp.Selection.font.Bold = True
            xlApp.Range("a" & Linea) = "Total Facturas Rechazadas siniestro:"
            xlApp.Range("b" & Linea) = Rs(0)
            Sinies = Rs(0)
        Rs.Close
        
        xlApp.Range("A" & Linea & ":B" & Linea).Select
        xlApp.Selection.Borders(xlDiagonalDown).LineStyle = xlNone
        xlApp.Selection.Borders(xlDiagonalUp).LineStyle = xlNone
        With xlApp.Selection.Borders(xlEdgeLeft)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeTop)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeRight)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideVertical)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideHorizontal)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        xlApp.Selection.Borders(xlDiagonalDown).LineStyle = xlNone
        xlApp.Selection.Borders(xlDiagonalUp).LineStyle = xlNone
        With xlApp.Selection.Borders(xlEdgeLeft)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeTop)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeRight)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideVertical)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Interior
            .ColorIndex = 35
            .Pattern = xlSolid
        End With
        Linea = Linea + 1
        
        xlApp.Range("A" & Linea).Select
        xlApp.Selection.font.Bold = True
        xlApp.Range("a" & Linea) = "Total Facturas Rechazadas:"
        xlApp.Range("b" & Linea) = Mante + Sinies
        
        xlApp.Range("A" & Linea & ":B" & Linea).Select
        xlApp.Selection.Borders(xlDiagonalUp).LineStyle = xlNone
        With xlApp.Selection.Borders(xlEdgeLeft)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeTop)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeRight)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideVertical)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideHorizontal)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        xlApp.Selection.Borders(xlDiagonalDown).LineStyle = xlNone
        xlApp.Selection.Borders(xlDiagonalUp).LineStyle = xlNone
        With xlApp.Selection.Borders(xlEdgeLeft)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeTop)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlEdgeRight)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Borders(xlInsideVertical)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        With xlApp.Selection.Interior
            .ColorIndex = 15
            .Pattern = xlSolid
        End With
        xlApp.Cells.Select
        xlApp.Cells.EntireColumn.AutoFit

        
    On Error GoTo 0
    Dim Nombre As String
    Rs.Open "select ruta from usuarios_ruta where idusuario=-22", Cn, 3, 1
    If Rs.EOF Then
         Ruta = App.Path
    Else
         Ruta = Rs!Ruta
    End If
    Nombre = "Informe_Semanal_" & format(FechaInicio, "YYYYMMDD") & "_" & format(FechaFin, "YYYYMMDD") & ".xls"
    'xlApp.Application.ActiveWorkbook.SaveAs filename:=Ruta & Nombre, FileFormat:=xlNormal
    xlApp.Application.ActiveWorkbook.SaveCopyAs Ruta & Nombre
     Set xlApp = Nothing
     KillProcess ("EXCEL.exe")
     Cn.Execute "drop table pp" & IdUsuActivo
End Sub


