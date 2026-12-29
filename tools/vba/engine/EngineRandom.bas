Attribute VB_Name = "EngineRandom"
Option Explicit

' The market generator (unit K-7a): xoshiro128** 1.1 with MurmurHash3-mixed trial seeds and Box-Muller normals,
' ported from tools/native_random.py in the S4 spike's 16-bit-half form. No sheet, no file, no text: a kernel module.
'
' A 32-bit word is held either in a Double as a whole number from 0 to 4,294,967,295 (the seed mix and the output)
' or as two 16-bit halves in Long (the state, h(0 To 7): high and low half of words a, b, c and d), so that Xor only
' ever meets 16-bit halves (port rule 14). No intermediate reaches 2^53, no Long product passes 2^27, no literal is
' hex (port rule 11), and a remainder of a Double is x - Int(x / p) * p (port rule 8).
'
' States of one stream: seeded (EngineRandom_SeedState), then advanced one word at a time (EngineRandom_NextWord).
' Invariants: equal (seed, trial) give equal words on every host (no host math); a year takes six words, in the
' order Python draws them; trials 1,001 to 2,000 are the caller's to map onto streams 1 to 1,000.

' 2^16 and 2^32 as whole numbers.
Private Const TWO16 As Double = 65536
Private Const TWO32 As Double = 4294967296#
' The seed counter's step 0x9E3779B9, and the halves of the finalizer's multipliers 0x85EBCA6B and 0xC2B2AE35.
Private Const SEED_STEP As Double = 2654435769#
Private Const MIX_A_HIGH As Double = 34283
Private Const MIX_A_LOW As Double = 51819
Private Const MIX_B_HIGH As Double = 49842
Private Const MIX_B_LOW As Double = 44597
' The largest seed and trial, and the most years a stream draws (native_random.normal_draws).
Private Const LARGEST_SEED As Double = 4294967295#
Private Const TRIAL_LIMIT As Long = 1000
Private Const YEAR_LIMIT As Long = 125
' The two whole numbers whose quotient is math.pi exactly: pi = 884279719003555 / 2^48 (port rules 10 and 11).
Private Const PI_NUMERATOR As Double = 884279719003555#
Private Const PI_DENOMINATOR As Double = 281474976710656#

' Refuse an input as Python's ValueError does, with Python's message.
' Rule: a refusal of the generator is the same refusal, with the same text, in both engines.
' Source: record:s4-generator
Private Sub Refuse(ByVal reason As String)
    Err.Raise ENGINE_ERROR, "EngineRandom", reason
End Sub

' x mod 2^32 for a whole number 0 <= x < 2^53.
' Rule: a Double remainder is x - Int(x / p) * p (port rule 8); dividing by a power of two is exact.
' Source: record:vba-port-rules
Private Function Mod32(ByVal x As Double) As Double
    Mod32 = x - Int(x / TWO32) * TWO32
End Function

' Bitwise xor of two words held as whole Doubles, through their 16-bit halves.
' Rule: Xor only on 16-bit halves held in Long (port rule 14).
' Source: record:vba-port-rules
Private Function Xor32(ByVal a As Double, ByVal b As Double) As Double
    Dim ah As Long
    Dim bh As Long
    Dim al As Long
    Dim bl As Long
    ah = Int(a / TWO16)
    bh = Int(b / TWO16)
    al = a - CDbl(ah) * TWO16
    bl = b - CDbl(bh) * TWO16
    Xor32 = CDbl(ah Xor bh) * TWO16 + CDbl(al Xor bl)
End Function

' The low 32 bits of a * m, where m = mHigh * 65536 + mLow, through 16-bit partial products: aLow * mLow is below
' 2^32, the cross sum below 2^33, and the last sum below 2^33.
' Rule: multiply a word by a large constant through 16-bit partial products (port rule 14).
' Source: record:vba-port-rules
Private Function Mul32(ByVal a As Double, ByVal mLow As Double, ByVal mHigh As Double) As Double
    Dim aHigh As Double
    Dim aLow As Double
    Dim cross As Double
    aHigh = Int(a / TWO16)
    aLow = a - aHigh * TWO16
    cross = aHigh * mLow + aLow * mHigh
    cross = cross - Int(cross / TWO16) * TWO16
    Mul32 = Mod32(aLow * mLow + cross * TWO16)
End Function

' The MurmurHash3 finalizer of one word: x ^= x >> 16; x *= 0x85EBCA6B; x ^= x >> 13; x *= 0xC2B2AE35; x ^= x >> 16.
' Rule: the trial seed is the finalizer of a distinct counter, as v1.7.0 seeds it.
' Source: record:s4-generator
' Python: native_random:_mix
Private Function FinalMix(ByVal v As Double) As Double
    v = Xor32(v, Int(v / TWO16))
    v = Mul32(v, MIX_A_LOW, MIX_A_HIGH)
    v = Xor32(v, Int(v / 8192))
    v = Mul32(v, MIX_B_LOW, MIX_B_HIGH)
    FinalMix = Xor32(v, Int(v / TWO16))
End Function

' The opening state of a trial's stream as eight 16-bit halves h(0 To 7). The seed is a whole number from 0 to
' 4,294,967,295 and the trial a whole number from 1 to 1,000, else Python's refusal. The largest counter before
' its remainder is about 1.1E13, below 2^53.
' Rule: word w (1 to 4) of trial t is the finalizer of (seed + (4 * (t - 1) + w) * 0x9E3779B9) mod 2^32.
' Source: record:s4-generator
' Python: native_random:seed_state
Public Sub EngineRandom_SeedState(ByVal seed As Double, ByVal trial As Double, ByRef h() As Long)
    Dim word As Long
    Dim value As Double
    If Not (seed >= 0 And seed <= LARGEST_SEED) Then
        Refuse "Seed must be a whole number from 0 to 4,294,967,295."
    ElseIf seed <> Int(seed) Then
        Refuse "Seed must be a whole number from 0 to 4,294,967,295."
    End If
    If Not (trial >= 1 And trial <= TRIAL_LIMIT) Then
        Refuse "Trial must be a whole number from 1 to 1,000."
    ElseIf trial <> Int(trial) Then
        Refuse "Trial must be a whole number from 1 to 1,000."
    End If
    ReDim h(0 To 7)
    For word = 1 To 4
        value = FinalMix(Mod32(seed + (4 * (trial - 1) + word) * SEED_STEP))
        h(2 * word - 2) = Int(value / TWO16)
        h(2 * word - 1) = value - CDbl(h(2 * word - 2)) * TWO16
    Next word
End Sub

' One xoshiro128** step: returns the 32-bit output rotl(b * 5, 7) * 9 as a whole Double and advances h(0 To 7).
' Every Long below is a 16-bit half, or a half's low bits times a power of two below 2^16: no product passes 2^16.
' Rule: the transition and output of xoshiro128** 1.1, on 16-bit halves (port rule 14).
' Source: record:s4-generator
' Python: native_random:next_word
Public Function EngineRandom_NextWord(ByRef h() As Long) As Double
    Dim ah As Long
    Dim al As Long
    Dim bh As Long
    Dim bl As Long
    Dim ch As Long
    Dim cl As Long
    Dim dh As Long
    Dim dl As Long
    Dim th As Long
    Dim tl As Long
    Dim r As Double
    Dim q As Double
    ah = h(0)
    al = h(1)
    bh = h(2)
    bl = h(3)
    ch = h(4)
    cl = h(5)
    dh = h(6)
    dl = h(7)
    ' result = rotl(b * 5 mod 2^32, 7) * 9 mod 2^32, in Double: b * 5 is below 2^35, the rotation's sum below 2^32.
    r = Mod32((CDbl(bh) * TWO16 + CDbl(bl)) * 5)
    q = Int(r / 33554432)
    r = (r - q * 33554432) * 128 + q
    EngineRandom_NextWord = Mod32(r * 9)
    ' shifted = b << 9 mod 2^32: the high half takes b's high 7 low bits and b's low half's top 9 bits.
    th = (bh Mod 128) * 512 + bl \ 128
    tl = (bl Mod 128) * 512
    ch = ch Xor ah
    cl = cl Xor al
    dh = dh Xor bh
    dl = dl Xor bl
    bh = bh Xor ch
    bl = bl Xor cl
    ah = ah Xor dh
    al = al Xor dl
    ch = ch Xor th
    cl = cl Xor tl
    ' d = rotl(d, 11): each half's low 5 bits move up 11 places and the other half's top 11 bits move down.
    th = (dh Mod 32) * 2048 + dl \ 32
    dl = (dl Mod 32) * 2048 + dh \ 32
    dh = th
    h(0) = ah
    h(1) = al
    h(2) = bh
    h(3) = bl
    h(4) = ch
    h(5) = cl
    h(6) = dh
    h(7) = dl
End Function

' math.pi exactly, from two whole numbers held in constants and divided at run time (port rules 10 and 11).
' Rule: a constant that is not a short whole number is built from whole numbers by exact steps.
' Source: record:vba-port-rules
Public Function EngineRandom_Pi() As Double
    Dim numerator As Double
    Dim denominator As Double
    numerator = PI_NUMERATOR
    denominator = PI_DENOMINATOR
    EngineRandom_Pi = numerator / denominator
End Function

' Refuse a stream of more years than Python draws: a whole number from 0 to 125.
' Rule: a stream draws at most 125 years, as normal_draws refuses more.
' Source: record:s4-generator
' Python: native_random:normal_draws
Public Sub EngineRandom_CheckYears(ByVal years As Double)
    If Not (years >= 0 And years <= YEAR_LIMIT) Then
        Refuse "Years must be a whole number from 0 to 125."
    ElseIf years <> Int(years) Then
        Refuse "Years must be a whole number from 0 to 125."
    End If
End Sub

' One year of six normal shocks into z(0 To 5) and its six words into w(0 To 5), in draw order: three Box-Muller
' pairs, each radius Sqr(-2 * Log((first + .5) / 2^32)) and angle ((2 * pi) * (second + .5)) / 2^32, left to right
' as Python evaluates them; the shocks are radius * Cos(angle), then radius * Sin(angle).
' Rule: six independent normal shocks a year, in stable column order (M8).
' Source: record:s4-generator
' Python: native_random:normal_draws
Public Sub EngineRandom_NormalYear(ByRef h() As Long, ByRef z() As Double, ByRef w() As Double)
    Dim pair As Long
    Dim first As Double
    Dim second As Double
    Dim radius As Double
    Dim angle As Double
    Dim twoPi As Double
    twoPi = 2 * EngineRandom_Pi()
    ReDim z(0 To 5)
    ReDim w(0 To 5)
    For pair = 0 To 2
        first = EngineRandom_NextWord(h)
        second = EngineRandom_NextWord(h)
        w(2 * pair) = first
        w(2 * pair + 1) = second
        radius = Sqr(-2 * Log((first + 0.5) / TWO32))
        angle = twoPi * (second + 0.5) / TWO32
        z(2 * pair) = radius * Cos(angle)
        z(2 * pair + 1) = radius * Sin(angle)
    Next pair
End Sub
