Attribute VB_Name = "AudM68k"
Option Explicit

' ---------------------------------------------------------------------------
' Scoped Motorola 68000 interpreter for the Rick Dangerous sound engine.
'
' The host machine drives MFP timers from the audio sample clock, so cycle
' counts and prefetch are not needed: execution runs until RTS/RTE reaches the
' RESET sentinel (or a crash/timeout). Instruction semantics, effective
' addresses and condition codes follow Musashi 3.32 (the reference core).
'
' Opcode scope comes from tools/audio/out/opcodes.csv: 207 distinct words.
' Implemented groups: MOVE/MOVEA, ORI/ANDI/SUBI/ADDI/EORI/CMPI, static bit ops,
' CLR/NEG/NOT/TST/SWAP/EXT, LEA, MOVEM, JMP/JSR/RTS/RTE/RESET, ADDQ/SUBQ/DBcc,
' BRA/BSR/Bcc, MOVEQ, OR/AND/EOR/CMP/CMPA, ADD/SUB/ADDA/SUBA, MULU/MULS,
' shifts/rotates, MOVE to/from SR.
' ---------------------------------------------------------------------------

Private Const F_C As Long = &H1&
Private Const F_V As Long = &H2&
Private Const F_Z As Long = &H4&
Private Const F_N As Long = &H8&
Private Const F_X As Long = &H10&

Private Const ADDR_MASK As Long = &HFFFFFF
Private Const SENTINEL_RESET As Long = &H502&
Private Const SENTINEL_RTE As Long = &H500&
Private Const RAM_SIZE As Long = &H400000&

Public gCpuD(0 To 7) As Long
Public gCpuA(0 To 7) As Long
Public gCpuPC As Long
Public gCpuSR As Long

Private mStop As Long          ' 1 = reset sentinel, 2 = crash
Private mInstr As Long
Private mMaxInstr As Long
Private mLastOp As Long
Private mLastPC As Long

Private mTraceOn As Boolean
Private mTraceF As Long
Private mTraceCount As Long
Private mTraceLimit As Long

' ---------------------------------------------------------------------------
' public entry points
' ---------------------------------------------------------------------------

Public Sub AudCpuResetRegs()
    Dim i As Long

    For i = 0 To 7
        gCpuD(i) = 0
        gCpuA(i) = 0
    Next i
    gCpuPC = 0
    gCpuSR = &H2700&
    mStop = 0
End Sub

' Runs from addr until the RESET sentinel (RTS/RTE return path). Returns True
' on clean stop, False on crash or timeout.
Public Function AudCpuRunFrom(ByVal addr As Long, Optional ByVal maxInstr As Long = 500000) As Boolean
    On Error GoTo entryErr
    gCpuA(7) = AudMemRead32(0)
    ' m68k_pulse_reset sets S + interrupt mask 7 and preserves the CCR bits.
    gCpuSR = (gCpuSR And &H1F&) Or &H2700&
    gCpuPC = addr And ADDR_MASK
    mStop = 0
    mInstr = 0
    mMaxInstr = maxInstr

    On Error GoTo cpuErr
    Do While mStop = 0
        mInstr = mInstr + 1
        If mInstr > mMaxInstr Then
            mStop = 2
            Exit Do
        End If
        Call ExecOne
    Loop
    If mStop = 2 Then
        Call RKLogLine("cpu: crash pc=" & Hex$(mLastPC) & " op=" & Hex$(mLastOp) & _
                       " instr=" & CStr(mInstr))
    End If
    AudCpuRunFrom = (mStop = 1)
    Exit Function

entryErr:
    mStop = 2
    Call RKLogLine("cpu: entry error addr=" & Hex$(addr) & " " & CStr(Err.Number) & " " & Err.Description)
    AudCpuRunFrom = False
    Exit Function

cpuErr:
    mStop = 2
    Call RKLogLine("cpu: error " & CStr(Err.Number) & " " & Err.Description & _
                   " at PC=" & Hex$(mLastPC) & " op=" & Hex$(mLastOp) & _
                   " instr=" & CStr(mInstr))
    AudCpuRunFrom = False
End Function

Public Function AudCpuStopCode() As Long
    AudCpuStopCode = mStop
End Function

Public Function AudCpuInstrCount() As Long
    AudCpuInstrCount = mInstr
End Function

Public Sub AudCpuTraceStart(ByVal path As String, ByVal limit As Long)
    mTraceF = FreeFile
    Open path For Output Access Write As #mTraceF
    mTraceCount = 0
    mTraceLimit = limit
    mTraceOn = True
End Sub

Public Sub AudCpuTraceStop()
    If Not mTraceOn Then Exit Sub
    mTraceOn = False
    Close #mTraceF
End Sub

Private Sub TraceLine()
    Dim s As String
    Dim i As Long

    If mTraceCount >= mTraceLimit Then
        mTraceOn = False
        Exit Sub
    End If

    s = HexN(gCpuPC, 6) & " " & HexN(AudMemRead16(gCpuPC), 4) & " " & HexN(gCpuSR, 4)
    For i = 0 To 7
        s = s & " " & HexN(gCpuD(i), 8)
    Next i
    For i = 0 To 7
        s = s & " " & HexN(gCpuA(i), 8)
    Next i
    Print #mTraceF, s
    mTraceCount = mTraceCount + 1
End Sub

Private Function HexN(ByVal v As Long, ByVal digits As Long) As String
    Dim s As String

    s = Hex$(v)
    Do While Len(s) < digits
        s = "0" & s
    Loop
    HexN = s
End Function

' ---------------------------------------------------------------------------
' fetch / flags
' ---------------------------------------------------------------------------

Private Function Fetch16() As Long
    Fetch16 = AudMemRead16(gCpuPC)
    gCpuPC = (gCpuPC + 2) And ADDR_MASK
End Function

Private Function Fetch32() As Long
    Dim hi As Long
    Dim lo As Long

    hi = Fetch16()
    lo = Fetch16()
    Fetch32 = DblToLong32(CDbl(hi) * 65536# + CDbl(lo))
End Function

Private Function Sign8(ByVal v As Long) As Long
    v = v And &HFF
    If v >= &H80 Then v = v - &H100
    Sign8 = v
End Function

Private Function Sign16(ByVal v As Long) As Long
    v = v And &HFFFF&
    If v >= &H8000& Then v = v - &H10000&
    Sign16 = v
End Function

Private Function Mask4(ByVal v As Long) As Long
    Mask4 = v And &HFFFFFFFF
End Function

Private Sub SetNZ(ByVal v As Long, ByVal sz As Long)
    Select Case sz
    Case 1
        If (v And &H80&) <> 0 Then gCpuSR = gCpuSR Or F_N Else gCpuSR = gCpuSR And Not F_N
        If (v And &HFF&) = 0 Then gCpuSR = gCpuSR Or F_Z Else gCpuSR = gCpuSR And Not F_Z
    Case 2
        If (v And &H8000&) <> 0 Then gCpuSR = gCpuSR Or F_N Else gCpuSR = gCpuSR And Not F_N
        If (v And &HFFFF&) = 0 Then gCpuSR = gCpuSR Or F_Z Else gCpuSR = gCpuSR And Not F_Z
    Case Else
        If v < 0 Then gCpuSR = gCpuSR Or F_N Else gCpuSR = gCpuSR And Not F_N
        If v = 0 Then gCpuSR = gCpuSR Or F_Z Else gCpuSR = gCpuSR And Not F_Z
    End Select
End Sub

Private Sub SetLogicFlags(ByVal v As Long, ByVal sz As Long)
    Call SetNZ(v, sz)
    gCpuSR = gCpuSR And Not (F_V Or F_C)
End Sub

' ---------------------------------------------------------------------------
' 8/16/32-bit add and sub with exact flags
' ---------------------------------------------------------------------------

Private Function AddSized(ByVal a As Long, ByVal b As Long, ByVal sz As Long, ByVal setX As Boolean) As Long
    Dim ua As Double
    Dim ub As Double
    Dim sum As Double
    Dim r As Long
    Dim c As Boolean
    Dim v As Boolean
    Dim signBit As Long

    Select Case sz
    Case 1
        ua = a And &HFF&
        ub = b And &HFF&
        sum = ua + ub
        c = (sum > 255#)
        r = CLng(sum) And &HFF&
        If r >= &H80 Then
            v = (((a Xor r) And (b Xor r)) And &H80&) <> 0
            r = r - &H100&
        Else
            v = (((a Xor r) And (b Xor r)) And &H80&) <> 0
        End If
    Case 2
        ua = a And &HFFFF&
        ub = b And &HFFFF&
        sum = ua + ub
        c = (sum > 65535#)
        r = CLng(sum) And &HFFFF&
        If r >= &H8000& Then
            v = (((a Xor r) And (b Xor r)) And &H8000&) <> 0
            r = r - &H10000&
        Else
            v = (((a Xor r) And (b Xor r)) And &H8000&) <> 0
        End If
    Case Else
        ua = a
        If ua < 0# Then ua = ua + 4294967296#
        ub = b
        If ub < 0# Then ub = ub + 4294967296#
        sum = ua + ub
        c = (sum >= 4294967296#)
        If c Then sum = sum - 4294967296#
        If sum >= 2147483648# Then sum = sum - 4294967296#
        r = CLng(sum)
        signBit = &H80000000
        v = (((a Xor r) And (b Xor r)) And signBit) <> 0
    End Select

    If setX Then
        If c Then gCpuSR = gCpuSR Or F_X Else gCpuSR = gCpuSR And Not F_X
    End If
    If c Then gCpuSR = gCpuSR Or F_C Else gCpuSR = gCpuSR And Not F_C
    If v Then gCpuSR = gCpuSR Or F_V Else gCpuSR = gCpuSR And Not F_V
    Call SetNZ(r, sz)
    AddSized = r
End Function

Private Function SubSized(ByVal a As Long, ByVal b As Long, ByVal sz As Long, ByVal setX As Boolean) As Long
    Dim ua As Double
    Dim ub As Double
    Dim diff As Double
    Dim r As Long
    Dim c As Boolean
    Dim v As Boolean
    Dim signBit As Long

    Select Case sz
    Case 1
        ua = a And &HFF&
        ub = b And &HFF&
        c = (ua < ub)
        diff = ua - ub
        r = CLng(diff) And &HFF&
        If r >= &H80 Then
            v = (((a Xor b) And (a Xor r)) And &H80&) <> 0
            r = r - &H100&
        Else
            v = (((a Xor b) And (a Xor r)) And &H80&) <> 0
        End If
    Case 2
        ua = a And &HFFFF&
        ub = b And &HFFFF&
        c = (ua < ub)
        diff = ua - ub
        r = CLng(diff) And &HFFFF&
        If r >= &H8000& Then
            v = (((a Xor b) And (a Xor r)) And &H8000&) <> 0
            r = r - &H10000&
        Else
            v = (((a Xor b) And (a Xor r)) And &H8000&) <> 0
        End If
    Case Else
        ua = a
        If ua < 0# Then ua = ua + 4294967296#
        ub = b
        If ub < 0# Then ub = ub + 4294967296#
        c = (ua < ub)
        diff = ua - ub
        If diff < 0# Then diff = diff + 4294967296#
        If diff >= 2147483648# Then diff = diff - 4294967296#
        r = CLng(diff)
        signBit = &H80000000
        v = (((a Xor b) And (a Xor r)) And signBit) <> 0
    End Select

    If setX Then
        If c Then gCpuSR = gCpuSR Or F_X Else gCpuSR = gCpuSR And Not F_X
    End If
    If c Then gCpuSR = gCpuSR Or F_C Else gCpuSR = gCpuSR And Not F_C
    If v Then gCpuSR = gCpuSR Or F_V Else gCpuSR = gCpuSR And Not F_V
    Call SetNZ(r, sz)
    SubSized = r
End Function

' ---------------------------------------------------------------------------
' effective addresses
' ---------------------------------------------------------------------------

Private Function EaIndexAddr(ByVal baseAddr As Long) As Long
    Dim e As Long
    Dim ir As Long
    Dim iv As Long
    Dim sc As Long
    Dim dp As Long

    e = Fetch16()
    ir = (e \ 4096) And 7
    If (e And &H8000&) <> 0 Then
        iv = gCpuA(ir)
    Else
        iv = gCpuD(ir)
        If (e And &H800&) = 0 Then iv = Sign16(iv)
    End If
    sc = (e \ 512) And 3
    Select Case sc
    Case 1: iv = DblToLong32(CDbl(iv) * 2#)
    Case 2: iv = DblToLong32(CDbl(iv) * 4#)
    Case 3: iv = DblToLong32(CDbl(iv) * 8#)
    End Select
    dp = Sign8(e And &HFF)
    EaIndexAddr = Add32(Add32(baseAddr, iv), dp)
End Function

' Address for control addressing modes, with no register side effects.
Private Function EaAddr(ByVal mode As Long, ByVal reg As Long) As Long
    Dim baseAddr As Long
    Dim ext As Long

    Select Case mode
    Case 2
        EaAddr = gCpuA(reg)
    Case 3
        EaAddr = gCpuA(reg)
    Case 4
        EaAddr = Sub32(gCpuA(reg), 1)
    Case 5
        ext = Sign16(Fetch16())
        EaAddr = Add32(gCpuA(reg), ext)
    Case 6
        EaAddr = EaIndexAddr(gCpuA(reg))
    Case 7
        Select Case reg
        Case 0
            EaAddr = Sign16(Fetch16())
        Case 1
            EaAddr = Fetch32()
        Case 2
            baseAddr = gCpuPC
            ext = Sign16(Fetch16())
            EaAddr = Add32(baseAddr, ext)
        Case 3
            baseAddr = gCpuPC
            EaAddr = EaIndexAddr(baseAddr)
        Case 4
            EaAddr = gCpuPC
        End Select
    End Select
End Function

Private Function EaRead(ByVal mode As Long, ByVal reg As Long, ByVal sz As Long) As Long
    Dim ad As Long
    Dim inc As Long
    Dim v As Long
    Dim baseAddr As Long
    Dim ext As Long

    Select Case mode
    Case 0
        v = gCpuD(reg)
        If sz = 1 Then v = v And &HFF& Else If sz = 2 Then v = v And &HFFFF&
    Case 1
        v = gCpuA(reg)
    Case 2
        ad = gCpuA(reg)
        v = ReadSized(ad, sz)
    Case 3
        ad = gCpuA(reg)
        v = ReadSized(ad, sz)
        inc = sz
        If sz = 1 And reg = 7 Then inc = 2
        gCpuA(reg) = Add32(gCpuA(reg), inc)
    Case 4
        inc = sz
        If sz = 1 And reg = 7 Then inc = 2
        gCpuA(reg) = Sub32(gCpuA(reg), inc)
        v = ReadSized(gCpuA(reg), sz)
    Case 5
        ad = Add32(gCpuA(reg), Sign16(Fetch16()))
        v = ReadSized(ad, sz)
    Case 6
        ad = EaIndexAddr(gCpuA(reg))
        v = ReadSized(ad, sz)
    Case 7
        Select Case reg
        Case 0
            ad = Sign16(Fetch16())
            v = ReadSized(ad, sz)
        Case 1
            ad = Fetch32()
            v = ReadSized(ad, sz)
        Case 2
            baseAddr = gCpuPC
            ext = Sign16(Fetch16())
            ad = Add32(baseAddr, ext)
            v = ReadSized(ad, sz)
        Case 3
            ad = EaIndexAddr(gCpuPC)
            v = ReadSized(ad, sz)
        Case 4
            If sz = 4 Then
                v = Fetch32()
            Else
                v = Fetch16()
                If sz = 1 Then v = v And &HFF&
            End If
        End Select
    End Select

    EaRead = v
End Function

Private Sub EaWrite(ByVal mode As Long, ByVal reg As Long, ByVal sz As Long, ByVal v As Long)
    Dim ad As Long
    Dim inc As Long
    Dim baseAddr As Long
    Dim ext As Long

    Select Case mode
    Case 0
        Select Case sz
        Case 1
            gCpuD(reg) = (gCpuD(reg) And &HFFFFFF00) Or (v And &HFF&)
        Case 2
            gCpuD(reg) = (gCpuD(reg) And &HFFFF0000) Or (v And &HFFFF&)
        Case Else
            gCpuD(reg) = v
        End Select
    Case 1
        gCpuA(reg) = v
    Case 2
        Call WriteSized(gCpuA(reg), sz, v)
    Case 3
        ad = gCpuA(reg)
        Call WriteSized(ad, sz, v)
        inc = sz
        If sz = 1 And reg = 7 Then inc = 2
        gCpuA(reg) = Add32(gCpuA(reg), inc)
    Case 4
        inc = sz
        If sz = 1 And reg = 7 Then inc = 2
        gCpuA(reg) = Sub32(gCpuA(reg), inc)
        Call WriteSized(gCpuA(reg), sz, v)
    Case 5
        ad = Add32(gCpuA(reg), Sign16(Fetch16()))
        Call WriteSized(ad, sz, v)
    Case 6
        ad = EaIndexAddr(gCpuA(reg))
        Call WriteSized(ad, sz, v)
    Case 7
        Select Case reg
        Case 0
            ad = Sign16(Fetch16())
            Call WriteSized(ad, sz, v)
        Case 1
            ad = Fetch32()
            Call WriteSized(ad, sz, v)
        Case 2
            baseAddr = gCpuPC
            ext = Sign16(Fetch16())
            ad = Add32(baseAddr, ext)
            Call WriteSized(ad, sz, v)
        Case 3
            ad = EaIndexAddr(gCpuPC)
            Call WriteSized(ad, sz, v)
        End Select
    End Select
End Sub

' Resolve a memory EA once, applying any postincrement/predecrement side effect.
Private Function EaMemAddr(ByVal mode As Long, ByVal reg As Long, ByVal sz As Long) As Long
    Dim inc As Long
    Dim baseAddr As Long
    Dim ext As Long

    Select Case mode
    Case 2
        EaMemAddr = gCpuA(reg)
    Case 3
        EaMemAddr = gCpuA(reg)
        inc = sz
        If sz = 1 And reg = 7 Then inc = 2
        gCpuA(reg) = Add32(gCpuA(reg), inc)
    Case 4
        inc = sz
        If sz = 1 And reg = 7 Then inc = 2
        gCpuA(reg) = Sub32(gCpuA(reg), inc)
        EaMemAddr = gCpuA(reg)
    Case 5
        EaMemAddr = Add32(gCpuA(reg), Sign16(Fetch16()))
    Case 6
        EaMemAddr = EaIndexAddr(gCpuA(reg))
    Case 7
        Select Case reg
        Case 0
            EaMemAddr = Sign16(Fetch16())
        Case 1
            EaMemAddr = Fetch32()
        Case 2
            baseAddr = gCpuPC
            ext = Sign16(Fetch16())
            EaMemAddr = Add32(baseAddr, ext)
        Case 3
            EaMemAddr = EaIndexAddr(gCpuPC)
        End Select
    End Select
End Function

' kind: 0 OR, 1 AND, 2 EOR, 3 ADD, 4 SUB, 5 NOT, 6 NEG
Private Function ApplyOp(ByVal kind As Long, ByVal v As Long, ByVal operand As Long, ByVal sz As Long) As Long
    Dim r As Long

    Select Case kind
    Case 0
        r = MaskSized(v Or operand, sz)
        Call SetLogicFlags(r, sz)
    Case 1
        r = MaskSized(v And operand, sz)
        Call SetLogicFlags(r, sz)
    Case 2
        r = MaskSized(v Xor operand, sz)
        Call SetLogicFlags(r, sz)
    Case 3
        r = AddSized(v, operand, sz, True)
    Case 4
        r = SubSized(v, operand, sz, True)
    Case 5
        r = MaskSized(Not v, sz)
        Call SetLogicFlags(r, sz)
    Case Else
        r = SubSized(0, v, sz, True)
    End Select
    ApplyOp = r
End Function

Private Sub EaRmW(ByVal mode As Long, ByVal reg As Long, ByVal sz As Long, _
                  ByVal kind As Long, ByVal operand As Long)
    Dim v As Long
    Dim r As Long
    Dim ad As Long

    If mode <= 1 Then
        v = EaRead(mode, reg, sz)
        r = ApplyOp(kind, v, operand, sz)
        Call EaWrite(mode, reg, sz, r)
    Else
        ad = EaMemAddr(mode, reg, sz)
        v = ReadSized(ad, sz)
        r = ApplyOp(kind, v, operand, sz)
        Call WriteSized(ad, sz, r)
    End If
End Sub

Private Function ReadSized(ByVal ad As Long, ByVal sz As Long) As Long
    Select Case sz
    Case 1
        ReadSized = AudMemRead8(ad)
    Case 2
        ReadSized = Sign16(AudMemRead16(ad))
    Case Else
        ReadSized = AudMemRead32(ad)
    End Select
End Function

Private Sub WriteSized(ByVal ad As Long, ByVal sz As Long, ByVal v As Long)
    Select Case sz
    Case 1
        Call AudMemWrite8(ad, v And &HFF&)
    Case 2
        Call AudMemWrite16(ad, v And &HFFFF&)
    Case Else
        Call AudMemWrite32(ad, v)
    End Select
End Sub

' ---------------------------------------------------------------------------
' condition codes
' ---------------------------------------------------------------------------

Private Function Cond(ByVal cc As Long) As Boolean
    Dim c As Boolean, z As Boolean, n As Boolean, v As Boolean

    c = (gCpuSR And F_C) <> 0
    z = (gCpuSR And F_Z) <> 0
    n = (gCpuSR And F_N) <> 0
    v = (gCpuSR And F_V) <> 0

    Select Case cc
    Case 0: Cond = True
    Case 1: Cond = False
    Case 2: Cond = (Not c) And (Not z)
    Case 3: Cond = c Or z
    Case 4: Cond = Not c
    Case 5: Cond = c
    Case 6: Cond = Not z
    Case 7: Cond = z
    Case 8: Cond = Not v
    Case 9: Cond = v
    Case 10: Cond = (Not v) And (Not n)
    Case 11: Cond = v Or n
    Case 12: Cond = (n = v)
    Case 13: Cond = (n <> v)
    Case 14: Cond = (Not z) And (n = v)
    Case 15: Cond = z Or (n <> v)
    End Select
End Function

' ---------------------------------------------------------------------------
' 32-bit primitive helpers (VB6 Long overflows, so wrap via Double)
' ---------------------------------------------------------------------------

Private Function Add32(ByVal a As Long, ByVal b As Long) As Long
    Dim d As Double
    d = CDbl(a) + CDbl(b)
    If d >= 2147483648# Then d = d - 4294967296#
    If d < -2147483648# Then d = d + 4294967296#
    Add32 = CLng(d)
End Function

Private Function Sub32(ByVal a As Long, ByVal b As Long) As Long
    Dim d As Double
    d = CDbl(a) - CDbl(b)
    If d >= 2147483648# Then d = d - 4294967296#
    If d < -2147483648# Then d = d + 4294967296#
    Sub32 = CLng(d)
End Function

Private Function Shl32(ByVal v As Long, ByVal n As Long) As Long
    Dim u As Double
    Dim p As Double

    If n <= 0 Then Shl32 = v: Exit Function
    If n >= 32 Then Shl32 = 0: Exit Function
    u = v
    If u < 0# Then u = u + 4294967296#
    p = u * (2# ^ n)
    p = p - Int(p / 4294967296#) * 4294967296#
    If p >= 2147483648# Then p = p - 4294967296#
    Shl32 = CLng(p)
End Function

Private Function Shr32Logical(ByVal v As Long, ByVal n As Long) As Long
    Dim u As Double

    If n <= 0 Then Shr32Logical = v: Exit Function
    If n >= 32 Then Shr32Logical = 0: Exit Function
    u = v
    If u < 0# Then u = u + 4294967296#
    Shr32Logical = CLng(Int(u / (2# ^ n)))
End Function

Private Function Shr32Arith(ByVal v As Long, ByVal n As Long) As Long
    Dim d As Double

    If n <= 0 Then Shr32Arith = v: Exit Function
    If n >= 32 Then
        If v < 0 Then Shr32Arith = -1 Else Shr32Arith = 0
        Exit Function
    End If
    d = Int(CDbl(v) / (2# ^ n))
    Shr32Arith = CLng(d)
End Function

' Bit (0-based from LSB) of a 32-bit value, treating it as unsigned.
Private Function Bit32(ByVal v As Long, ByVal n As Long) As Boolean
    Dim u As Double
    Dim p As Double

    u = v
    If u < 0# Then u = u + 4294967296#
    p = Int(u / (2# ^ n))
    Bit32 = ((p - Int(p / 2#) * 2#) <> 0#)
End Function

' ---------------------------------------------------------------------------
' execution
' ---------------------------------------------------------------------------

Private Sub ExecOne()
    Dim op As Long

    mLastPC = gCpuPC
    If mTraceOn Then Call TraceLine()
    op = Fetch16()
    mLastOp = op
    Select Case (op \ 4096)
    Case 0: Call Exec0(op)
    Case 1: Call ExecMove(op, 1)
    Case 2: Call ExecMove(op, 4)
    Case 3: Call ExecMove(op, 2)
    Case 4: Call Exec4(op)
    Case 5: Call Exec5(op)
    Case 6: Call Exec6(op)
    Case 7: Call Exec7(op)
    Case 8: Call ExecLogicArith(op, 8)
    Case 9: Call ExecLogicArith(op, 9)
    Case &HA
        mStop = 2
    Case &HB: Call ExecLogicArith(op, &HB)
    Case &HC: Call ExecLogicArith(op, &HC)
    Case &HD: Call ExecLogicArith(op, &HD)
    Case &HE: Call ExecShift(op)
    Case Else
        mStop = 2
    End Select
End Sub

' --- group 1/2/3: MOVE / MOVEA ---------------------------------------------
Private Sub ExecMove(ByVal op As Long, ByVal sz As Long)
    Dim dstReg As Long
    Dim dstMode As Long
    Dim srcMode As Long
    Dim srcReg As Long
    Dim v As Long

    dstReg = (op \ 512) And 7
    dstMode = (op \ 64) And 7
    srcMode = (op \ 8) And 7
    srcReg = op And 7

    v = EaRead(srcMode, srcReg, sz)

    If dstMode = 1 Then
        If sz = 1 Then
            mStop = 2
            Exit Sub
        End If
        If sz = 2 Then
            gCpuA(dstReg) = Sign16(v)
        Else
            gCpuA(dstReg) = v
        End If
        Exit Sub
    End If

    Call EaWrite(dstMode, dstReg, sz, v)
    Call SetLogicFlags(v, sz)
End Sub

' --- group 0: immediate ops and static bit ops -----------------------------
Private Sub Exec0(ByVal op As Long)
    Dim subop As Long
    Dim sz As Long
    Dim mode As Long
    Dim reg As Long
    Dim imm As Long
    Dim v As Long
    Dim r As Long
    Dim bitNum As Long
    Dim oldBit As Boolean
    Dim mask As Long
    Dim dynReg As Long
    Dim dynOp As Long
    Dim dynAd As Long

    subop = (op \ 256) And &HF
    sz = SizeFromBits((op \ 64) And 3)
    mode = (op \ 8) And 7
    reg = op And 7

    Select Case subop
    Case 1, 3, 5, 7
        ' Dynamic bit ops: BTST/BCHG/BCLR/BSET Dn,<ea>.
        dynReg = (op \ 512) And 7
        dynOp = (op \ 64) And 3
        If mode = 0 Then
            bitNum = gCpuD(dynReg) And 31
            oldBit = Bit32(gCpuD(reg), bitNum)
            If dynOp <> 0 Then
                Select Case dynOp
                Case 1: gCpuD(reg) = ToggleBit32(gCpuD(reg), bitNum)
                Case 2: gCpuD(reg) = ClearBit32(gCpuD(reg), bitNum)
                Case 3: gCpuD(reg) = SetBit32(gCpuD(reg), bitNum)
                End Select
            End If
        Else
            dynAd = EaMemAddr(mode, reg, 1)
            v = ReadSized(dynAd, 1) And &HFF&
            bitNum = gCpuD(dynReg) And 7
            mask = CLng(2# ^ bitNum)
            oldBit = ((v And mask) <> 0)
            If dynOp <> 0 Then
                Select Case dynOp
                Case 1: v = v Xor mask
                Case 2: v = v And Not mask
                Case 3: v = v Or mask
                End Select
                Call WriteSized(dynAd, 1, v)
            End If
        End If
        If oldBit Then gCpuSR = gCpuSR And Not F_Z Else gCpuSR = gCpuSR Or F_Z
        Exit Sub
    Case 0, 2, 4, 6, 8, &HA, &HC
        ' ORI/ANDI/SUBI/ADDI/static-bit/EORI/CMPI
        If subop = 8 Then
            bitNum = Fetch16()
            If mode = 0 Then
                oldBit = Bit32(gCpuD(reg), bitNum And 31)
                Select Case (op \ 64) And 3
                Case 0
                Case 1
                    gCpuD(reg) = ToggleBit32(gCpuD(reg), bitNum And 31)
                Case 2
                    gCpuD(reg) = ClearBit32(gCpuD(reg), bitNum And 31)
                Case 3
                    gCpuD(reg) = SetBit32(gCpuD(reg), bitNum And 31)
                End Select
            Else
                Dim ad As Long
                ad = EaMemAddr(mode, reg, 1)
                v = ReadSized(ad, 1) And &HFF&
                mask = CLng(2# ^ (bitNum And 7))
                oldBit = ((v And mask) <> 0)
                Select Case (op \ 64) And 3
                Case 0
                Case 1
                    v = v Xor mask
                Case 2
                    v = v And Not mask
                Case 3
                    v = v Or mask
                End Select
                If ((op \ 64) And 3) <> 0 Then Call WriteSized(ad, 1, v)
            End If
            If oldBit Then gCpuSR = gCpuSR And Not F_Z Else gCpuSR = gCpuSR Or F_Z
            Exit Sub
        End If

        imm = ReadImmediate(sz)

        If subop = &HC Then
            v = EaRead(mode, reg, sz)
            r = SubSized(v, imm, sz, False)
            Exit Sub
        End If

        ' ORI/ANDI/EORI to CCR/SR
        If mode = 7 And reg = 4 Then
            Select Case subop
            Case 0
                If sz = 2 Then gCpuSR = gCpuSR Or (imm And &HFFFF&) Else gCpuSR = gCpuSR Or (imm And &H1F&)
            Case 2
                gCpuSR = gCpuSR And (imm And &HFFFF&)
            Case &HA
                gCpuSR = gCpuSR Xor (imm And &H1F&)
            End Select
            Exit Sub
        End If

        Select Case subop
        Case 0: Call EaRmW(mode, reg, sz, 0, imm)
        Case 2: Call EaRmW(mode, reg, sz, 1, imm)
        Case 4: Call EaRmW(mode, reg, sz, 4, imm)
        Case 6: Call EaRmW(mode, reg, sz, 3, imm)
        Case &HA: Call EaRmW(mode, reg, sz, 2, imm)
        End Select
    Case Else
        mStop = 2
    End Select
End Sub

Private Function ReadImmediate(ByVal sz As Long) As Long
    Dim v As Long

    If sz = 4 Then
        ReadImmediate = Fetch32()
    Else
        v = Fetch16()
        If sz = 1 Then v = v And &HFF&
        ReadImmediate = v
    End If
End Function

Private Function SizeFromBits(ByVal b As Long) As Long
    Select Case b
    Case 0: SizeFromBits = 1
    Case 1: SizeFromBits = 2
    Case 2: SizeFromBits = 4
    Case Else: SizeFromBits = 0
    End Select
End Function

Private Function MaskSized(ByVal v As Long, ByVal sz As Long) As Long
    Select Case sz
    Case 1: MaskSized = v And &HFF&
    Case 2: MaskSized = v And &HFFFF&
    Case Else: MaskSized = v
    End Select
End Function

Private Function ToggleBit32(ByVal v As Long, ByVal n As Long) As Long
    ToggleBit32 = v Xor BitValue(n)
End Function

Private Function ClearBit32(ByVal v As Long, ByVal n As Long) As Long
    ClearBit32 = v And Not BitValue(n)
End Function

Private Function SetBit32(ByVal v As Long, ByVal n As Long) As Long
    SetBit32 = v Or BitValue(n)
End Function

' --- group 4: misc ---------------------------------------------------------
Private Sub Exec4(ByVal op As Long)
    Dim sz As Long
    Dim mode As Long
    Dim reg As Long
    Dim dreg As Long
    Dim v As Long
    Dim r As Long
    Dim mask As Long
    Dim i As Long
    Dim ad As Long
    Dim ret As Long
    sz = SizeFromBits((op \ 64) And 3)
    mode = (op \ 8) And 7
    reg = op And 7

    ' MOVE from SR / CCR
    If (op And &HFFC0&) = &H40C0& Then
        Call EaWrite(mode, reg, 2, gCpuSR)
        Exit Sub
    End If
    If (op And &HFFC0&) = &H42C0& Then
        Call EaWrite(mode, reg, 2, gCpuSR And &H1F&)
        Exit Sub
    End If
    ' MOVE to CCR / SR
    If (op And &HFFC0&) = &H44C0& Then
        v = EaRead(mode, reg, 2)
        gCpuSR = (gCpuSR And &HFFF0&) Or (v And &H1F&)
        Exit Sub
    End If
    If (op And &HFFC0&) = &H46C0& Then
        v = EaRead(mode, reg, 2)
        gCpuSR = v And &HFFFF&
        Exit Sub
    End If

    Select Case (op And &HFF00&)
    Case &H4200&
        If sz = 0 Then mStop = 2: Exit Sub
        Call EaWrite(mode, reg, sz, 0)
        gCpuSR = gCpuSR And Not (F_N Or F_V Or F_C)
        gCpuSR = gCpuSR Or F_Z
        Exit Sub
    Case &H4400&
        If sz = 0 Then mStop = 2: Exit Sub
        Call EaRmW(mode, reg, sz, 6, 0)
        Exit Sub
    Case &H4600&
        If sz = 0 Then mStop = 2: Exit Sub
        Call EaRmW(mode, reg, sz, 5, 0)
        Exit Sub
    Case &H4A00&
        If sz = 0 Then mStop = 2: Exit Sub
        v = EaRead(mode, reg, sz)
        Call SetLogicFlags(v, sz)
        Exit Sub
    End Select

    ' SWAP
    If (op And &HFFF8&) = &H4840& Then
        v = gCpuD(reg)
        r = DblToLong32(CDbl(v And &HFFFF&) * 65536# + CDbl((v \ 65536) And &HFFFF&))
        gCpuD(reg) = r
        Call SetLogicFlags(r, 4)
        Exit Sub
    End If

    ' EXT.W / EXT.L
    If (op And &HFFF8&) = &H4880& Then
        v = Sign8(gCpuD(reg))
        gCpuD(reg) = (gCpuD(reg) And &HFFFF0000) Or (v And &HFFFF&)
        Call SetLogicFlags(v, 2)
        Exit Sub
    End If
    If (op And &HFFF8&) = &H48C0& Then
        v = Sign16(gCpuD(reg))
        gCpuD(reg) = v
        Call SetLogicFlags(v, 4)
        Exit Sub
    End If

    ' MOVEM to memory (predecrement); size is bit 6 only.
    If (op And &HFF80&) = &H4880& Then
        If (op And &H40&) <> 0 Then sz = 4 Else sz = 2
        mask = Fetch16()
        ad = gCpuA(reg)
        For i = 0 To 15
            If (mask And CLng(2# ^ i)) <> 0 Then
                ad = Sub32(ad, sz)
                Call WriteSized(ad, sz, RegDA(15 - i))
            End If
        Next i
        gCpuA(reg) = ad
        Exit Sub
    End If
    ' MOVEM from memory (postincrement); size is bit 6 only.
    If (op And &HFF80&) = &H4C80& Then
        If (op And &H40&) <> 0 Then sz = 4 Else sz = 2
        mask = Fetch16()
        ad = gCpuA(reg)
        For i = 0 To 15
            If (mask And CLng(2# ^ i)) <> 0 Then
                Call SetRegDA(i, ReadSized(ad, sz))
                ad = Add32(ad, sz)
            End If
        Next i
        gCpuA(reg) = ad
        Exit Sub
    End If

    ' LEA
    If (op And &HF1C0&) = &H41C0& Then
        dreg = (op \ 512) And 7
        gCpuA(dreg) = EaAddr(mode, reg)
        Exit Sub
    End If

    ' 4E00 misc
    Select Case op
    Case &H4E70&
        mStop = 1
    Case &H4E71&
        ' NOP
    Case &H4E73&
        v = AudMemRead16(gCpuA(7))
        gCpuA(7) = Add32(gCpuA(7), 2)
        ret = AudMemRead32(gCpuA(7))
        gCpuA(7) = Add32(gCpuA(7), 4)
        gCpuSR = v And &HFFFF&
        gCpuPC = ret And ADDR_MASK
    Case &H4E75&
        ret = AudMemRead32(gCpuA(7))
        gCpuA(7) = Add32(gCpuA(7), 4)
        gCpuPC = ret And ADDR_MASK
    Case &H4E76&
        If (gCpuSR And F_V) <> 0 Then Call TrapVector(7)
    Case &H4E77&
        v = AudMemRead16(gCpuA(7))
        gCpuA(7) = Add32(gCpuA(7), 2)
        gCpuSR = (gCpuSR And &HFFE0&) Or (v And &H1F&)
        ret = AudMemRead32(gCpuA(7))
        gCpuA(7) = Add32(gCpuA(7), 4)
        gCpuPC = ret And ADDR_MASK
    Case Else
        If (op And &HFFC0&) = &H4E80& Then
            ad = EaAddr(mode, reg)
            ret = gCpuPC
            gCpuA(7) = Sub32(gCpuA(7), 4)
            Call AudMemWrite32(gCpuA(7), ret)
            gCpuPC = ad And ADDR_MASK
        ElseIf (op And &HFFC0&) = &H4EC0& Then
            gCpuPC = EaAddr(mode, reg) And ADDR_MASK
        Else
            mStop = 2
        End If
    End Select
End Sub

Private Function RegDA(ByVal i As Long) As Long
    If i < 8 Then RegDA = gCpuD(i) Else RegDA = gCpuA(i - 8)
End Function

Private Sub SetRegDA(ByVal i As Long, ByVal v As Long)
    If i < 8 Then
        gCpuD(i) = v
    Else
        gCpuA(i - 8) = v
    End If
End Sub

Private Sub TrapVector(ByVal n As Long)
    Dim vec As Long
    Dim pc As Long

    vec = n * 4
    pc = AudMemRead32(vec)
    gCpuA(7) = Sub32(gCpuA(7), 4)
    Call AudMemWrite32(gCpuA(7), gCpuPC)
    gCpuA(7) = Sub32(gCpuA(7), 2)
    Call AudMemWrite16(gCpuA(7), gCpuSR)
    gCpuSR = &H2700&
    gCpuPC = pc And ADDR_MASK
End Sub

' --- group 5: ADDQ/SUBQ/DBcc ----------------------------------------------
Private Sub Exec5(ByVal op As Long)
    Dim data As Long
    Dim sz As Long
    Dim mode As Long
    Dim reg As Long
    Dim v As Long
    Dim r As Long
    Dim disp As Long
    Dim cc As Long
    Dim low As Long
    Dim basePc As Long

    data = (op \ 512) And 7
    If data = 0 Then data = 8

    ' DBcc
    If (op And &HF0F8&) = &H50C8& Then
        cc = (op \ 256) And &HF
        reg = op And 7
        basePc = gCpuPC
        disp = Sign16(Fetch16())
        If Not Cond(cc) Then
            low = (gCpuD(reg) And &HFFFF&) - 1
            gCpuD(reg) = (gCpuD(reg) And &HFFFF0000) Or (low And &HFFFF&)
            If (low And &HFFFF&) <> &HFFFF& Then gCpuPC = (basePc + disp) And ADDR_MASK
        End If
        Exit Sub
    End If

    sz = SizeFromBits((op \ 64) And 3)
    mode = (op \ 8) And 7
    reg = op And 7

    If sz = 0 Then mStop = 2: Exit Sub

    If mode = 1 Then
        If (op And &H100&) <> 0 Then
            gCpuA(reg) = Sub32(gCpuA(reg), data)
        Else
            gCpuA(reg) = Add32(gCpuA(reg), data)
        End If
        Exit Sub
    End If

    If (op And &H100&) <> 0 Then
        Call EaRmW(mode, reg, sz, 4, data)
    Else
        Call EaRmW(mode, reg, sz, 3, data)
    End If
End Sub

' --- group 6: BRA/BSR/Bcc --------------------------------------------------
Private Sub Exec6(ByVal op As Long)
    Dim cc As Long
    Dim disp8 As Long
    Dim disp As Long
    Dim ret As Long
    Dim basePc As Long

    cc = (op \ 256) And &HF
    disp8 = op And &HFF&
    basePc = gCpuPC
    If disp8 = 0 Then
        disp = Sign16(Fetch16())
    Else
        disp = Sign8(disp8)
    End If

    If cc = 1 Then
        ret = gCpuPC
        gCpuA(7) = Sub32(gCpuA(7), 4)
        Call AudMemWrite32(gCpuA(7), ret)
        gCpuPC = (basePc + disp) And ADDR_MASK
    ElseIf Cond(cc) Then
        gCpuPC = (basePc + disp) And ADDR_MASK
    End If
End Sub

' --- group 7: MOVEQ --------------------------------------------------------
Private Sub Exec7(ByVal op As Long)
    Dim d As Long
    Dim reg As Long

    reg = (op \ 512) And 7
    d = Sign8(op And &HFF&)
    gCpuD(reg) = d
    Call SetLogicFlags(d, 4)
End Sub

' --- groups 8/9/B/C/D: OR/SUB/CMP/AND/ADD ---------------------------------
Private Sub ExecLogicArith(ByVal op As Long, ByVal grp As Long)
    Dim opmode As Long
    Dim sz As Long
    Dim mode As Long
    Dim reg As Long
    Dim dreg As Long
    Dim v As Long
    Dim r As Long
    Dim srcIsEa As Boolean

    opmode = (op \ 64) And 7
    mode = (op \ 8) And 7
    reg = op And 7
    dreg = (op \ 512) And 7

    ' ADDA/SUBA/CMPA (groups 9/B/D, opmode 3 or 7)
    If (grp = 9 Or grp = &HB Or grp = &HD) And (opmode = 3 Or opmode = 7) Then
        If opmode = 3 Then sz = 2 Else sz = 4
        v = EaRead(mode, reg, sz)
        If sz = 2 Then v = Sign16(v)
        If grp = &HB Then
            r = SubSized(gCpuA(dreg), v, 4, False)
        ElseIf grp = 9 Then
            gCpuA(dreg) = Sub32(gCpuA(dreg), v)
        Else
            gCpuA(dreg) = Add32(gCpuA(dreg), v)
        End If
        Exit Sub
    End If

    ' MULU/MULS (groups C, opmode 3/7)
    If grp = &HC And (opmode = 3 Or opmode = 7) Then
        v = EaRead(mode, reg, 2)
        If opmode = 7 Then v = Sign16(v)
        If opmode = 3 Then
            r = DblToLong32(CDbl(v And &HFFFF&) * CDbl(gCpuD(dreg) And &HFFFF&))
        Else
            r = DblToLong32(CDbl(Sign16(v)) * CDbl(Sign16(gCpuD(dreg))))
        End If
        gCpuD(dreg) = r
        Call SetLogicFlags(r, 4)
        Exit Sub
    End If

    ' DIVU/DIVS not used by the engine (absent from the opcode census).
    If grp = 8 And (opmode = 3 Or opmode = 7) Then mStop = 2: Exit Sub
    If grp = &HC And (opmode = 3 Or opmode = 7) Then mStop = 2: Exit Sub

    sz = SizeFromBits(opmode And 3)
    If sz = 0 Then mStop = 2: Exit Sub

    ' direction: opmode 0-2 = EA -> Dn; 4-6 = Dn -> EA
    srcIsEa = (opmode <= 2)
    If srcIsEa Then
        v = EaRead(mode, reg, sz)
        Select Case grp
        Case 8
            r = MaskSized(gCpuD(dreg) Or v, sz)
            gCpuD(dreg) = MergeSized(gCpuD(dreg), r, sz)
            Call SetLogicFlags(r, sz)
        Case 9
            r = SubSized(gCpuD(dreg), v, sz, True)
            gCpuD(dreg) = MergeSized(gCpuD(dreg), r, sz)
        Case &HB
            r = SubSized(gCpuD(dreg), v, sz, False)
        Case &HC
            r = MaskSized(gCpuD(dreg) And v, sz)
            gCpuD(dreg) = MergeSized(gCpuD(dreg), r, sz)
            Call SetLogicFlags(r, sz)
        Case &HD
            r = AddSized(gCpuD(dreg), v, sz, True)
            gCpuD(dreg) = MergeSized(gCpuD(dreg), r, sz)
        End Select
    Else
        Select Case grp
        Case 8: Call EaRmW(mode, reg, sz, 0, gCpuD(dreg))
        Case 9: Call EaRmW(mode, reg, sz, 4, gCpuD(dreg))
        Case &HB: Call EaRmW(mode, reg, sz, 2, gCpuD(dreg))
        Case &HC: Call EaRmW(mode, reg, sz, 1, gCpuD(dreg))
        Case &HD: Call EaRmW(mode, reg, sz, 3, gCpuD(dreg))
        End Select
    End If
End Sub

Private Function MergeSized(ByVal old As Long, ByVal v As Long, ByVal sz As Long) As Long
    Select Case sz
    Case 1: MergeSized = (old And &HFFFFFF00) Or (v And &HFF&)
    Case 2: MergeSized = (old And &HFFFF0000) Or (v And &HFFFF&)
    Case Else: MergeSized = v
    End Select
End Function

' --- group E: shifts and rotates ------------------------------------------
Private Sub ExecShift(ByVal op As Long)
    Dim sz As Long
    Dim reg As Long
    Dim typ As Long
    Dim count As Long
    Dim leftDir As Boolean
    Dim v As Long
    Dim r As Long
    Dim carry As Boolean
    Dim oldSign As Boolean
    Dim newSign As Boolean
    Dim vFlag As Boolean
    Dim k As Long
    Dim x As Boolean

    If (op And &H20&) <> 0 Then
        ' register-count or memory shift; memory form (size=11) is not in scope
        If ((op \ 64) And 3) = 3 Then mStop = 2: Exit Sub
        reg = op And 7
        count = gCpuD((op \ 512) And 7) And &H3F
    Else
        If ((op \ 64) And 3) = 3 Then mStop = 2: Exit Sub
        reg = op And 7
        count = (op \ 512) And 7
        If count = 0 Then count = 8
    End If

    sz = SizeFromBits((op \ 64) And 3)
    If sz = 0 Then mStop = 2: Exit Sub
    typ = (op \ 8) And 3
    leftDir = (op And &H100&) <> 0

    If count = 0 Then Exit Sub

    v = MaskSized(gCpuD(reg), sz)
    If sz = 4 Then
        ' keep the full signed value for 32-bit arithmetic
        v = gCpuD(reg)
    End If

    vFlag = False
    carry = False
    x = (gCpuSR And F_X) <> 0

    Select Case typ
    Case 0 ' AS
        If leftDir Then
            For k = 1 To count
                oldSign = BitSized(v, sz, sz * 8 - 1)
                carry = oldSign
                v = ShlSized(v, sz, 1)
                newSign = BitSized(v, sz, sz * 8 - 1)
                If oldSign <> newSign Then vFlag = True
            Next k
            gCpuSR = gCpuSR And Not F_X
            If carry Then gCpuSR = gCpuSR Or F_X
            gCpuSR = gCpuSR Or F_V
            If Not vFlag Then gCpuSR = gCpuSR And Not F_V
            gCpuSR = gCpuSR And Not F_C
            If carry Then gCpuSR = gCpuSR Or F_C
        Else
            For k = 1 To count
                carry = BitSized(v, sz, 0)
                v = ShrSizedArith(v, sz, 1)
            Next k
            gCpuSR = gCpuSR And Not F_V
            gCpuSR = gCpuSR And Not F_X
            If carry Then gCpuSR = gCpuSR Or F_X
            gCpuSR = gCpuSR And Not F_C
            If carry Then gCpuSR = gCpuSR Or F_C
        End If

    Case 1 ' LS
        For k = 1 To count
            If leftDir Then
                carry = BitSized(v, sz, sz * 8 - 1)
                v = ShlSized(v, sz, 1)
            Else
                carry = BitSized(v, sz, 0)
                v = ShrSizedLogical(v, sz, 1)
            End If
        Next k
        gCpuSR = gCpuSR And Not (F_V Or F_X Or F_C)
        If carry Then gCpuSR = gCpuSR Or F_X
        If carry Then gCpuSR = gCpuSR Or F_C

    Case 2 ' ROX
        For k = 1 To count
            If leftDir Then
                carry = BitSized(v, sz, sz * 8 - 1)
                v = ShlSized(v, sz, 1)
                If x Then v = SetBitSized(v, sz, 0)
            Else
                carry = BitSized(v, sz, 0)
                v = ShrSizedLogical(v, sz, 1)
                If x Then v = SetBitSized(v, sz, sz * 8 - 1)
            End If
            x = carry
        Next k
        gCpuSR = gCpuSR And Not (F_V Or F_C)
        If carry Then gCpuSR = gCpuSR Or F_C
        gCpuSR = gCpuSR And Not F_X
        If x Then gCpuSR = gCpuSR Or F_X

    Case 3 ' RO
        For k = 1 To count
            If leftDir Then
                carry = BitSized(v, sz, sz * 8 - 1)
                v = ShlSized(v, sz, 1)
                If carry Then v = SetBitSized(v, sz, 0)
            Else
                carry = BitSized(v, sz, 0)
                v = ShrSizedLogical(v, sz, 1)
                If carry Then v = SetBitSized(v, sz, sz * 8 - 1)
            End If
        Next k
        gCpuSR = gCpuSR And Not (F_V Or F_C)
        If carry Then gCpuSR = gCpuSR Or F_C
    End Select

    gCpuD(reg) = MergeSized(gCpuD(reg), v, sz)
    Call SetNZ(v, sz)
End Sub

Private Function DblToLong32(ByVal d As Double) As Long
    d = d - Int(d / 4294967296#) * 4294967296#
    If d >= 2147483648# Then d = d - 4294967296#
    DblToLong32 = CLng(d)
End Function

Private Function BitValue(ByVal n As Long) As Long
    If n >= 31 Then
        BitValue = &H80000000
    Else
        BitValue = CLng(2# ^ n)
    End If
End Function

Private Function BitSized(ByVal v As Long, ByVal sz As Long, ByVal n As Long) As Boolean
    If sz = 4 Then
        BitSized = Bit32(v, n)
    Else
        BitSized = ((v And CLng(2# ^ n)) <> 0)
    End If
End Function

Private Function SetBitSized(ByVal v As Long, ByVal sz As Long, ByVal n As Long) As Long
    If sz = 4 Then
        SetBitSized = v Or BitValue(n)
    Else
        SetBitSized = MaskSized(v Or CLng(2# ^ n), sz)
    End If
End Function

Private Function ShlSized(ByVal v As Long, ByVal sz As Long, ByVal n As Long) As Long
    Select Case sz
    Case 1: ShlSized = (v * 2) And &HFF&
    Case 2: ShlSized = (v * 2) And &HFFFF&
    Case Else: ShlSized = Shl32(v, n)
    End Select
End Function

Private Function ShrSizedLogical(ByVal v As Long, ByVal sz As Long, ByVal n As Long) As Long
    Select Case sz
    Case 1
        ShrSizedLogical = (v And &HFF&) \ 2
    Case 2
        ShrSizedLogical = (v And &HFFFF&) \ 2
    Case Else
        ShrSizedLogical = Shr32Logical(v, n)
    End Select
End Function

Private Function ShrSizedArith(ByVal v As Long, ByVal sz As Long, ByVal n As Long) As Long
    Dim d As Long

    Select Case sz
    Case 1
        d = CLng(Int(CDbl(v) / 2#)) And &HFF&
        If (d And &H80&) <> 0 Then d = d - &H100&
        ShrSizedArith = d
    Case 2
        d = CLng(Int(CDbl(v) / 2#)) And &HFFFF&
        If (d And &H8000&) <> 0 Then d = d - &H10000&
        ShrSizedArith = d
    Case Else
        ShrSizedArith = Shr32Arith(v, n)
    End Select
End Function
