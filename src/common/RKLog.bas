Attribute VB_Name = "RKLog"
Option Explicit

#Const USE_LOG = 0

Public gLogPath As String
Private gLogReady As Boolean

Public Sub RKLogInit()
    #If USE_LOG Then
        gLogPath = RKAppDir() & "RickVB6.log"
        On Error Resume Next
        Dim f As Integer
        f = FreeFile
        Open gLogPath For Output As #f
        Print #f, "RickVB6 log"
        Close #f
    #End If
    gLogReady = True
    On Error GoTo 0
End Sub

Public Sub RKLogLine(ByVal s As String)
    #If USE_LOG Then
        If Not gLogReady Then Exit Sub
        On Error Resume Next
        Dim f As Integer
        f = FreeFile
        Open gLogPath For Append As #f
        Print #f, Format$(Now, "hh:nn:ss") & " " & s
        Close #f
    #End If
    On Error GoTo 0
End Sub

Public Sub RKLogClose()
    gLogReady = False
End Sub
