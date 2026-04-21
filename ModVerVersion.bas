Attribute VB_Name = "ModVerVersion"
Option Explicit

Private Declare Function GetFileVersionInfo Lib "Version.dll" Alias "GetFileVersionInfoA" (ByVal lptstrFilename As String, ByVal dwhandle As Long, ByVal dwlen As Long, lpData As Any) As Long
Private Declare Function GetFileVersionInfoSize Lib "Version.dll" Alias "GetFileVersionInfoSizeA" (ByVal lptstrFilename As String, lpdwHandle As Long) As Long
Declare Sub CopyMem Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As Long)
Declare Function VerQueryValue Lib "Version.dll" Alias "VerQueryValueA" (pBlock As Byte, ByVal lpSubBlock As String, lplpBuffer As Long, puLen As Long) As Long

Public Type VS_FIXEDFILEINFO '   52 Bytes
    dwSignature     As Long
    dwStrucVersion  As Long
    dwFileVersionMS As Long
    dwFileVersionLS As Long
    dwProductVersionMS As Long
    dwProductVersionLS As Long
    dwFileFlagsMask As Long
    dwFileFlags     As Long
    dwFileOS        As Long
    dwFileType      As Long
    dwFileSubtype   As Long
    dwFileDateMS    As Long
    dwFileDateLS    As Long
End Type

Public Function VerVersion(NombreArchivo As String) As String
    Dim sFileVer    As VS_FIXEDFILEINFO

    sFileVer = GetFileVersion(UCase$(NombreArchivo))                        'get the versioning of that dll
    VerVersion = CalcVersion(sFileVer.dwFileVersionMS) & "." & CalcVersion(sFileVer.dwFileVersionLS) 'calc the version
End Function

Public Function GetFileVersion(sFileName As String) As VS_FIXEDFILEINFO
    Dim lFreeSize As Long
    Dim tVerBuf() As Byte
    Dim sVerInfo As VS_FIXEDFILEINFO
    Dim lDI As Long
    Dim lFreeHandle As Long
    Dim lpBufPtr As Long
    
    lFreeSize = GetFileVersionInfoSize(sFileName, lFreeHandle)
    If lFreeSize Then
        If lFreeSize > 64000 Then lFreeSize = 64000                 'make sure the lFreeSize is never greater than 64k
        ReDim tVerBuf(lFreeSize)
        GetFileVersionInfo sFileName, 0&, lFreeSize, tVerBuf(0)
        VerQueryValue tVerBuf(0), "\" & "", lpBufPtr, lFreeSize
        CopyMem sVerInfo, ByVal lpBufPtr, lFreeSize
    End If
    GetFileVersion = sVerInfo
End Function

Public Function CalcVersion(lVerNum As Long) As String
    Dim iMajor As Integer
    Dim iMinor As Integer
    
    iMajor = CInt(lVerNum / &H10000)
    iMinor = CInt(lVerNum And &HFFFF&)
    CalcVersion = CStr(iMajor) + "." + LTrim(CStr(iMinor))
End Function

Public Sub VerVersionexe()
Dim Vers1 As String
Dim Vers2 As String
Dim Uni As String
    On Error GoTo kk
    Open App.Path & "\actualiza.dat" For Input As #1
    Line Input #1, Uni
    Close (1)
        Vers1 = VerVersion(Uni & "\" & App.EXEName & ".exe")
        Vers2 = VerVersion(App.Path & "\" & App.EXEName & ".exe")
        If Vers1 <> Vers2 Then
            Shell App.Path & "\actualiza.exe " & App.EXEName & ""
        End If
        Exit Sub
kk:
End Sub
