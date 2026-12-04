Attribute VB_Name = "RKData"
Option Explicit

#Const DATA_USEFILE = 0

#If DATA_USEFILE = 0 Then

    Private Declare Sub CopyMemBin Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As Long)
    Private Declare Sub CopyMemStr Lib "kernel32" Alias "RtlMoveMemory" (ByVal Destination As String, Source As Any, ByVal Length As Long)
    
    Private mData()     As Byte
    Private mDataSize   As Long
    
    Public Function LoadPakFile(ByRef pFileName As String, ByRef pData() As Byte, Optional ByRef pFileSize As Long) As Boolean
        Dim vMagic   As String * 4
        Dim vName    As String * 56
        Dim vPakFile As String
        Dim vFile    As String
        Dim vDirOfs  As Long
        Dim vDirLen  As Long
        Dim vFileOfs As Long
        Dim vFileLen As Long
        Dim vDataOfs As Long
        Dim vCount   As Long
        Dim i        As Long
        Dim f        As Integer
        
        If mDataSize = 0 Then
            mData = LoadResData(101, "CUSTOM")
            mDataSize = UBound(mData) + 1
        End If
        
        If mDataSize Then
            
            CopyMemBin vDirOfs, mData(4), 4
            CopyMemBin vDirLen, mData(4 + 4), 4
            vCount = vDirLen \ 64
            For i = 0 To vCount - 1
                vDataOfs = vDirOfs + i * 64
                CopyMemStr vName, mData(vDataOfs), 56
                vFile = App.path & "\data\" & Replace$(Left$(vName, InStr(1, vName, vbNullChar) - 1), "/", "\")
                If StrComp(vFile, pFileName, vbTextCompare) = 0 Then
                    CopyMemBin vFileOfs, mData(vDataOfs + 56), 4
                    CopyMemBin vFileLen, mData(vDataOfs + 56 + 4), 4
                    ReDim pData(vFileLen - 1)
                    CopyMemBin pData(0), mData(vFileOfs), vFileLen
                    pFileSize = vFileLen
                    LoadPakFile = True
                    Exit For
                End If
            Next
        
        End If
    
    End Function

#Else

    Private Declare Function GetFileAttributes Lib "kernel32" Alias "GetFileAttributesA" (ByVal lpFileName As String) As Long
    
    Public Function LoadPakFile(ByRef pFileName As String, ByRef pData() As Byte, Optional ByRef pFileSize As Long) As Boolean
        Dim vMagic   As String * 4
        Dim vName    As String * 56
        Dim vPakFile As String
        Dim vFile    As String
        Dim vDirOfs  As Long
        Dim vDirLen  As Long
        Dim vFileOfs As Long
        Dim vFileLen As Long
        Dim vCount   As Long
        Dim i        As Long
        Dim f        As Integer
    
        'Debug.Print pFileName
        vPakFile = App.path & "\data.pak"
        If GetFileAttributes(vPakFile) <> -1 Then
            f = FreeFile
            Open vPakFile For Binary Access Read Lock Write As #f
            Get #f, , vMagic
            Get #f, , vDirOfs
            Get #f, , vDirLen
            vCount = vDirLen \ 64
            'ReDim entries(0 To n - 1)
            For i = 0 To vCount - 1
                Get #f, vDirOfs + i * 64 + 1, vName
                vFile = App.path & "\data\" & Replace$(Left$(vName, InStr(1, vName, vbNullChar) - 1), "/", "\")
                If StrComp(vFile, pFileName, vbTextCompare) = 0 Then
                    Get #f, , vFileOfs
                    Get #f, , vFileLen
                    ReDim pData(vFileLen - 1)
                    Get #f, vFileOfs + 1, pData
                    pFileSize = vFileLen
                    LoadPakFile = True
                    Exit For
                End If
            Next
            Close #f
        End If
    
    End Function

#End If
