Attribute VB_Name = "RD2Mem"
Option Explicit

' ---------------------------------------------------------------------------
' RD2 1 MB big-endian RAM model (rd2_mem.c / rd2_mem.h).
' All accesses mask the address to 20 bits, like the reference.
' ---------------------------------------------------------------------------

Public Const RD2_RAM_SIZE As Long = &H100000&

Public gRd2Ram() As Byte

Public Sub RD2MemInit()
    ReDim gRd2Ram(0 To RD2_RAM_SIZE - 1)
End Sub

Public Function RD2Rb(ByVal addr As Long) As Long
    RD2Rb = gRd2Ram(addr And &HFFFFF&)
End Function

Public Sub RD2Wb(ByVal addr As Long, ByVal v As Long)
    gRd2Ram(addr And &HFFFFF&) = v And &HFF
End Sub

Public Function RD2Rw(ByVal addr As Long) As Long
    Dim a As Long
    a = addr And &HFFFFF&
    RD2Rw = (gRd2Ram(a) * 256&) + gRd2Ram((a + 1) And &HFFFFF&)
End Function

Public Function RD2Rws(ByVal addr As Long) As Long
    Dim v As Long
    v = RD2Rw(addr)
    If v >= &H8000& Then RD2Rws = v - &H10000& Else RD2Rws = v
End Function

Public Sub RD2Ww(ByVal addr As Long, ByVal v As Long)
    Dim a As Long
    a = addr And &HFFFFF&
    v = v And &HFFFF&
    gRd2Ram(a) = (v \ 256) And &HFF
    gRd2Ram((a + 1) And &HFFFFF&) = v And &HFF
End Sub

Public Function RD2Rl(ByVal addr As Long) As Long
    Dim a As Long
    Dim v As Double
    a = addr And &HFFFFF&
    v = gRd2Ram(a) * 16777216# + gRd2Ram((a + 1) And &HFFFFF&) * 65536# + _
        gRd2Ram((a + 2) And &HFFFFF&) * 256# + gRd2Ram((a + 3) And &HFFFFF&)
    If v >= 2147483648# Then v = v - 4294967296#
    RD2Rl = CLng(v)
End Function

Public Sub RD2Wl(ByVal addr As Long, ByVal v As Long)
    Dim a As Long
    Dim u As Double
    a = addr And &HFFFFF&
    u = v
    If u < 0 Then u = u + 4294967296#
    gRd2Ram(a) = CLng(Fix(u / 16777216#)) And &HFF
    gRd2Ram((a + 1) And &HFFFFF&) = CLng(Fix(u / 65536#)) And &HFF
    gRd2Ram((a + 2) And &HFFFFF&) = CLng(Fix(u / 256#)) And &HFF
    gRd2Ram((a + 3) And &HFFFFF&) = CLng(Fix(u - Int(u / 256#) * 256#)) And &HFF
End Sub

' Fast contiguous RAM copy/fill (host helper; ranges stay inside the 1 MB model).
Public Sub RD2Copy(ByVal dst As Long, ByVal src As Long, ByVal n As Long)
    If n <= 0 Then Exit Sub
    Call CopyMemory(gRd2Ram(dst And &HFFFFF&), gRd2Ram(src And &HFFFFF&), n)
End Sub

Public Sub RD2Fill(ByVal dst As Long, ByVal value As Long, ByVal n As Long)
    Dim i As Long
    Dim a As Long
    a = dst And &HFFFFF&
    value = value And &HFF
    For i = 0 To n - 1
        gRd2Ram(a + i) = value
    Next i
End Sub
