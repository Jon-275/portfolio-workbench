Attribute VB_Name = "EngineSchedule"
Option Explicit

' Piecewise-linear rule schedules and the local arithmetic that walks them.
' Python: tools/risk_engine/schedule.py, and the plain arithmetic of state_schedules._Ops.
'
' A local value is v + s*t + q*t*t, t dollars of draw past the position. It lives in a slot:
' LNew returns a slot number, and LV, LS and LQ read its three parts. Every slot of a quote
' is forgotten by EngineSchedule_Reset, which each quote calls first, so a quote reads only
' its own slots. In plain mode (EngineSchedule_SetPlain) every operation is the value at one
' point, as state_schedules._Ops(None) computes it: s and q are zero, max and min compare the
' values, and a schedule is read with value_at.
'
' A schedule is one rule as pieces a + b * (measure - anchor) between ascending knots, one
' more piece than knots; each knot is owned by the piece below it (OWNER_LEFT) or above it
' (OWNER_RIGHT). The trace notes how far the draw can move before a rule changes piece.
'
' Nothing here raises an error for a shape the schedules do not describe. The first such
' finding sets the quote's status (EngineSchedule_Refuse) and later ones are ignored, so the
' status is the reason Python raises first. Every division is guarded before it is made.
' BIG, T0, JUMP and NEAR arrive through the exact transport (port rule 10).

Public Const OWNER_NONE As Long = 0
Public Const OWNER_LEFT As Long = 1
Public Const OWNER_RIGHT As Long = 2

' The status of a quote: 0 when it is priced, else the reason Python gives (tests/engine_quote_fixture.STATUS).
Public Const QS_PRICED As Long = 0
Public Const QS_SALE_RANGE As Long = 1
Public Const QS_STATE_NOT_FINITE As Long = 2
Public Const QS_STATE_NEGATIVE As Long = 3
Public Const QS_SHARED_FIRST_YEAR As Long = 4
Public Const QS_SHARED_NOT_FINITE As Long = 5
Public Const QS_SHARED_NO_HOUSEHOLD As Long = 6
Public Const QS_DRAW_ABOVE_CAPACITY As Long = 7
Public Const QS_BAD_SIDE As Long = 8
Public Const QS_TAKEOVER_ORDER As Long = 9
Public Const QS_REVIEW_CUBIC As Long = 10
Public Const QS_REVIEW_RATIO_DENOMINATOR As Long = 11
Public Const QS_REVIEW_MOVING_RATIO As Long = 12
Public Const QS_REVIEW_CALIFORNIA_STEPS As Long = 13
Public Const QS_REVIEW_MISSOURI_HOUSEHOLD As Long = 14
Public Const QS_REVIEW_OWNED As Long = 15
Public Const QS_REVIEW_MISSOURI_AT_PAR As Long = 16
Public Const QS_NOT_PORTED As Long = 17
Public Const QS_SIGNED_ZERO As Long = 18
' The exception class Python raises for each status (EngineSchedule_StatusClass, unit K-5b): none when priced, a
' ValueError (1 to 9), a NeedsReview (10 to 16), or a refusal only VBA makes (17 and 18), where Python prices.
Public Const QC_PRICED As Long = 0
Public Const QC_VALUE_ERROR As Long = 1
Public Const QC_NEEDS_REVIEW As Long = 2
Public Const QC_VBA_ONLY As Long = 3

Private Const SCHEDULE_FAULT As Long = 20720
Private Const SLOT_LIMIT As Long = 8192
Private Const CHANGE_LIMIT As Long = 1024
Private Const SCHEDULE_LIMIT As Long = 64

' The three parts of a slot: a local value is LV + LS*t + LQ*t*t. A slot is written once, where it is made.
' Public for the annual loop, which reads it with the module in front. Only this module writes it (port rule 25).
Public mV(1 To 8192) As Double
Public mS(1 To 8192) As Double
Public mQ(1 To 8192) As Double
' Two slots every quote starts with: the values 0 and 1, which no draw moves.
Public Const SLOT_ZERO As Long = 1
Public Const SLOT_ONE As Long = 2
' Which of its two slots Extreme gives.
Public Const WANT_LARGER As Long = 1
Public Const WANT_SMALLER As Long = -1
Private mUsed As Long
' True in plain mode, and the status of the quote so far: QS_PRICED, or the first reason found.
' Public for the annual loop, which reads it with the module in front. Only this module writes it (port rule 25).
Public mPlain As Boolean
Public mStatus As Long

Private mBig As Double
' The probe offset T0, and the distance within which two changes are at one place (schedule.T0 and NEAR).
' Public for the annual loop, which reads it with the module in front. Only this module writes it (port rule 25).
Public mT0 As Double
Public mNear As Double
Private mJump As Double

Private mSide As Long
' The changes the trace noted: how many, and of each the distance, rule, jump flag and owner.
' Public for the annual loop, which reads it with the module in front. Only this module writes it (port rule 25).
Public mChTotal As Long
Public mChDistance(1 To 1024) As Double
Public mChRule(1 To 1024) As Long
Public mChJump(1 To 1024) As Boolean
Public mChOwner(1 To 1024) As Long
Private mQuadratic As Boolean

' A compact California forecast keeps six scalars and one physical placeholder piece.
' mCa holds the logical knot count, threshold, interval, credit, reduction and multiplier.
' A zero logical count here means the ordinary dense storage, including a constant schedule.
Public Const CA_DENSE_KNOTS As Long = 4096
Private mCa(1 To 64, 1 To 6) As Double
Private mSealCa(1 To 64, 1 To 6) As Double
Private mCaFiniteBound As Double
Private mSchTotal As Long
Private mSchRule(1 To 64) As Long
Private mSchKnotFirst(1 To 64) As Long
Private mSchKnotCount(1 To 64) As Long
Private mSchPieceFirst(1 To 64) As Long
Private mSchAnchored(1 To 64) As Boolean
Private mBandCapacity As Long
Private mSealCapacity As Long
Private mKnotTotal As Long
Private mPieceTotal As Long
Private mKnot() As Double
Private mKnotOwner() As Long
Private mPieceA() As Double
Private mPieceB() As Double
Private mAnchor() As Double

' A copy of the schedule store as the year's load left it (EngineSchedule_Seal), for the purity check (I6).
Private mSealSchTotal As Long
Private mSealKnotTotal As Long
Private mSealPieceTotal As Long
Private mSealSch(1 To 64, 1 To 5) As Double
Private mSealKnot() As Double
Private mSealPiece() As Double

' Stop with an internal fault: a bound of this module was passed. Never a refusal of a request.
' Rule: a bound of the kernel is a fault of the program, so it stops the run and changes no result.
' Source: record:run-states-and-invariants
Private Sub Fault(ByVal reason As String)
    Err.Raise SCHEDULE_FAULT, "EngineSchedule", reason
End Sub

' Stop when a quote needs more slots than there are.
' Rule: a bound of the kernel is a fault of the program, so it stops the run and changes no result.
' Source: record:run-states-and-invariants
Private Sub SlotsFull()
    Fault "A quote used more local slots than the kernel holds."
End Sub

' Set the four constants of the walk. In Python: schedule.BIG, T0, JUMP and NEAR.
' Rule: the probe offset and the jump size are search tolerances, the same in both engines.
' Source: record:search-tolerances
Public Sub EngineSchedule_SetConstants(ByVal big As Double, ByVal t0 As Double, ByVal jump As Double, _
                                       ByVal near As Double)
    EngineFunding_RevokeAnnual
    mBig = big
    mT0 = t0
    mJump = jump
    mNear = near
End Sub

' The distance that means no further change. In Python: schedule.BIG.
' Rule: "no further change" is a valid answer, given as a large finite number, never infinity.
' Source: record:schedule-format, record:vba-port-rules
Public Function EngineSchedule_Big() As Double
    EngineSchedule_Big = mBig
End Function

' Forget every slot, the trace and the status, and choose the side. Called at the start of each quote.
' Rule: a quote is a pure function, so nothing of the last quote is left.
' Source: record:engine-modules
Public Sub EngineSchedule_Reset(ByVal side As Long)
    mV(SLOT_ZERO) = 0
    mS(SLOT_ZERO) = 0
    mQ(SLOT_ZERO) = 0
    mV(SLOT_ONE) = 1
    mS(SLOT_ONE) = 0
    mQ(SLOT_ONE) = 0
    mUsed = SLOT_ONE
    mChTotal = 0
    mQuadratic = False
    mStatus = QS_PRICED
    mSide = side
    mPlain = False
End Sub

' Switch plain mode on or off: the value at one point, as state_schedules._Ops(None) computes it.
' Rule: the price at one point and the traced schedule are the same arithmetic.
' Source: record:s3-one-state-form
Public Sub EngineSchedule_SetPlain(ByVal plain As Boolean)
    mPlain = plain
End Sub

' Keep the first reason a request is refused; a later one is ignored, as Python stops at the first.
' Rule: the first reason stands, because Python stops at the first.
' Source: record:parity-contract
Public Sub EngineSchedule_Refuse(ByVal code As Long)
    If mStatus = QS_PRICED Then mStatus = code
End Sub

' The status of the quote so far: QS_PRICED, or the first reason found.
' Rule: a request a schedule cannot price is refused, never priced in another way.
' Source: record:s3-one-state-form
Public Function EngineSchedule_Status() As Long
    EngineSchedule_Status = mStatus
End Function

' The side the trace describes: 1 after the position, -1 before it.
' Rule: the piece just before a point and the piece just after it are read apart.
' Source: record:schedule-format
Public Function EngineSchedule_Side() As Long
    EngineSchedule_Side = mSide
End Function

' A new slot holding v + s*t + q*t*t.
' Rule: on each piece a value is a line, or a quadratic where a registered rule makes it so.
' Source: record:schedule-format
Public Function LNew(ByVal v As Double, ByVal s As Double, ByVal q As Double) As Long
    If mUsed >= SLOT_LIMIT Then SlotsFull
    mUsed = mUsed + 1
    mV(mUsed) = v
    mS(mUsed) = s
    mQ(mUsed) = q
    LNew = mUsed
End Function

' A local value that does not move with the draw.
' Rule: an amount that no draw changes has no slope and no curvature.
' Source: record:schedule-format
' Python: risk_engine.state_schedules:_const
Public Function LConst(ByVal x As Double) As Long
    If mUsed >= SLOT_LIMIT Then SlotsFull
    mUsed = mUsed + 1
    mV(mUsed) = x
    mS(mUsed) = 0
    mQ(mUsed) = 0
    LConst = mUsed
End Function

' The value part of a slot.
' Rule: the first answer of a schedule is the value at the draw itself.
' Source: record:schedule-format
Public Function LV(ByVal a As Long) As Double
    LV = mV(a)
End Function

' The slope part of a slot.
' Rule: the second answer of a schedule is the slope of the piece just after the draw.
' Source: record:schedule-format
Public Function LS(ByVal a As Long) As Double
    LS = mS(a)
End Function

' The curvature part of a slot.
' Rule: a piece may be a quadratic, and then its curvature is not zero.
' Source: record:schedule-format
Public Function LQ(ByVal a As Long) As Double
    LQ = mQ(a)
End Function

' Put values(1) to values(count) in new slots, one after the other, and return the first: LConst for each.
' Rule: a constant slot has no slope and no curvature.
' Source: record:s3-one-state-form
Public Function LConstRun(ByRef values() As Double, ByVal count As Long) As Long
    Dim k As Long
    If mUsed + count > SLOT_LIMIT Then SlotsFull
    For k = 1 To count
        mV(mUsed + k) = values(k)
        mS(mUsed + k) = 0
        mQ(mUsed + k) = 0
    Next k
    LConstRun = mUsed + 1
    mUsed = mUsed + count
End Function

' a + b, part by part. In Python: schedule.add, or _Ops.add in plain mode.
' Rule: a sum is linear in both values, so it adds no rule change.
' Source: record:schedule-format
' Python: risk_engine.schedule:add
Public Function LAdd(ByVal a As Long, ByVal b As Long) As Long
    If mUsed >= SLOT_LIMIT Then SlotsFull
    mUsed = mUsed + 1
    mV(mUsed) = mV(a) + mV(b)
    If mPlain Then
        mS(mUsed) = 0
        mQ(mUsed) = 0
    Else
        mS(mUsed) = mS(a) + mS(b)
        mQ(mUsed) = mQ(a) + mQ(b)
    End If
    LAdd = mUsed
End Function

' a - b, part by part. In Python: schedule.sub, or _Ops.sub in plain mode.
' Rule: a difference is linear in both values, so it adds no rule change.
' Source: record:schedule-format
' Python: risk_engine.schedule:sub
Public Function LSub(ByVal a As Long, ByVal b As Long) As Long
    If mUsed >= SLOT_LIMIT Then SlotsFull
    mUsed = mUsed + 1
    mV(mUsed) = mV(a) - mV(b)
    If mPlain Then
        mS(mUsed) = 0
        mQ(mUsed) = 0
    Else
        mS(mUsed) = mS(a) - mS(b)
        mQ(mUsed) = mQ(a) - mQ(b)
    End If
    LSub = mUsed
End Function

' The slot a plus the number x: LAdd(a, LConst(x)) in one step.
' Rule: the same slot as with a constant slot, whose slope and curvature are 0 (the 0 stays: it turns -0 into 0).
' Source: record:s3-one-state-form
Public Function LPlus(ByVal a As Long, ByVal x As Double) As Long
    If mUsed >= SLOT_LIMIT Then SlotsFull
    mUsed = mUsed + 1
    mV(mUsed) = mV(a) + x
    If mPlain Then
        mS(mUsed) = 0
        mQ(mUsed) = 0
    Else
        mS(mUsed) = mS(a) + 0#
        mQ(mUsed) = mQ(a) + 0#
    End If
    LPlus = mUsed
End Function

' The slot a less the number x: LSub(a, LConst(x)) in one step.
' Rule: the same slot as with a constant slot, whose slope and curvature are 0 (LSub takes 0 away too: a -0 stays -0).
' Source: record:s3-one-state-form
Public Function LMinus(ByVal a As Long, ByVal x As Double) As Long
    If mUsed >= SLOT_LIMIT Then SlotsFull
    mUsed = mUsed + 1
    mV(mUsed) = mV(a) - x
    If mPlain Then
        mS(mUsed) = 0
        mQ(mUsed) = 0
    Else
        mS(mUsed) = mS(a) - 0#
        mQ(mUsed) = mQ(a) - 0#
    End If
    LMinus = mUsed
End Function

' The number x less the slot a: LSub(LConst(x), a) in one step.
' Rule: the same slot as with a constant slot, whose slope and curvature are 0 (0 less the slope: a slope of 0 or -0 gives 0).
' Source: record:s3-one-state-form
Public Function LFrom(ByVal x As Double, ByVal a As Long) As Long
    If mUsed >= SLOT_LIMIT Then SlotsFull
    mUsed = mUsed + 1
    mV(mUsed) = x - mV(a)
    If mPlain Then
        mS(mUsed) = 0
        mQ(mUsed) = 0
    Else
        mS(mUsed) = 0# - mS(a)
        mQ(mUsed) = 0# - mQ(a)
    End If
    LFrom = mUsed
End Function

' k * a, part by part. In Python: schedule.scale, or _Ops.scale in plain mode.
' Rule: an amount times a constant stays on the same piece.
' Source: record:schedule-format
' Python: risk_engine.schedule:scale
Public Function LScale(ByVal k As Double, ByVal a As Long) As Long
    If mUsed >= SLOT_LIMIT Then SlotsFull
    mUsed = mUsed + 1
    mV(mUsed) = k * mV(a)
    If mPlain Then
        mS(mUsed) = 0
        mQ(mUsed) = 0
    Else
        mS(mUsed) = k * mS(a)
        mQ(mUsed) = k * mQ(a)
    End If
    LScale = mUsed
End Function

' a / k, each part divided. In Python: _Ops.div. The caller guarantees k is not zero.
' Rule: Missouri's chart is read on the amount divided by the year's scale.
' Source: record:s3-one-state-form
Public Function LDiv(ByVal a As Long, ByVal k As Double) As Long
    If mPlain Then
        LDiv = LConst(mV(a) / k)
    Else
        LDiv = LNew(mV(a) / k, mS(a) / k, mQ(a) / k)
    End If
End Function

' The product of two local values. In Python: schedule.mul; a term above degree two is refused.
' Rule: a product may reach degree two; anything higher needs review.
' Source: record:schedule-format
' Python: risk_engine.schedule:mul
Public Function LMul(ByVal a As Long, ByVal b As Long) As Long
    If mPlain Then
        LMul = LConst(mV(a) * mV(b))
        Exit Function
    End If
    If mS(a) * mQ(b) <> 0 Or mQ(a) * mS(b) <> 0 Or mQ(a) * mQ(b) <> 0 Then EngineSchedule_Refuse QS_REVIEW_CUBIC
    LMul = LNew(mV(a) * mV(b), mV(a) * mS(b) + mS(a) * mV(b), mV(a) * mQ(b) + mS(a) * mS(b) + mQ(a) * mV(b))
End Function

' Whether v + s*t + q*t*t is above (1) or below (-1) zero T0 past the position.
' Rule: "just after" and "just before" are read at the probe offset, not at the point itself.
' Source: record:schedule-format
' Python: risk_engine.schedule:_standing
Private Function Standing(ByVal v As Double, ByVal s As Double, ByVal q As Double) As Long
    Dim t As Double
    Dim at As Double
    t = CDbl(mSide) * mT0
    at = v + s * t + (q * t) * t
    If at = 0 Then at = CDbl(mSide) * (s + (2 * q) * t)
    If at = 0 Then at = q
    If at > 0 Then
        Standing = 1
    ElseIf at < 0 Then
        Standing = -1
    End If
End Function

' The smallest t > after with v + s*t + q*t*t = 0. Sets found to False when there is none.
' A slope of zero with a curvature that is not zero would take its root from the sign of that zero (copysign);
' VBA cannot read it, so it is refused.
' Rule: a quadratic piece needs both of its roots.
' Source: record:schedule-format
' Python: risk_engine.schedule:first_root_after
Private Function FirstRootAfter(ByVal v As Double, ByVal s As Double, ByVal q As Double, ByVal after As Double, _
                                ByRef found As Boolean) As Double
    Dim root As Double
    Dim inside As Double
    Dim half As Double
    Dim r As Double
    Dim first As Double
    Dim second As Double
    found = False
    If q = 0 Then
        If s = 0 Then Exit Function
        root = -v / s
        If root > after Then
            found = True
            FirstRootAfter = root
        End If
        Exit Function
    End If
    inside = s * s - (4 * q) * v
    If inside < 0 Then Exit Function
    r = Sqr(inside)
    If s = 0 And r <> 0 Then
        EngineSchedule_Refuse QS_SIGNED_ZERO
        Exit Function
    End If
    If s < 0 Then r = -r
    half = -(s + r) / 2
    If half <> 0 Then
        first = half / q
        second = v / half
    Else
        first = 0
        second = 0
    End If
    If first > after Then
        found = True
        FirstRootAfter = first
    End If
    If second > after Then
        If Not found Or second < FirstRootAfter Then FirstRootAfter = second
        found = True
    End If
End Function

' The smallest t > after with v + s*t + q*t*t = 0, for the funding walk (unit K-5b): found is False when there is
' none, and signedZero True when a zero slope with a curvature that is not zero refuses the root. The quote's own
' status is left as it was, so the walk's root calls are counted apart from the quote's.
' Rule: the first paying request of a piece comes from both roots (I5); a root VBA cannot sign is refused, named.
' Source: record:the-walk-in-vba
Public Function EngineSchedule_FirstRootAfter(ByVal v As Double, ByVal s As Double, ByVal q As Double, _
                                              ByVal after As Double, ByRef found As Boolean, _
                                              ByRef signedZero As Boolean) As Double
    Dim held As Long
    held = mStatus
    mStatus = QS_PRICED
    EngineSchedule_FirstRootAfter = FirstRootAfter(v, s, q, after, found)
    signedZero = (mStatus = QS_SIGNED_ZERO)
    mStatus = held
End Function

' The exception class Python raises for a quote status: QC_PRICED, QC_VALUE_ERROR (1 to 9), QC_NEEDS_REVIEW
' (10 to 16) or QC_VBA_ONLY (17 NotPorted, 18 SignedZero). Status 15 (owned brokerage) is mixed: Python raises it
' as a NeedsReview (quote_local) and as a ValueError (quote, a draw that is not an exact decimal); it is classed
' NeedsReview, and the walk never meets it (owned brokerage is refused NotPorted before the walk).
' Rule: a quote the schedules cannot describe is review; a bad input is a fault; VBA's own refusals are named.
' Source: record:the-walk-in-vba
Public Function EngineSchedule_StatusClass(ByVal status As Long) As Long
    If status = QS_PRICED Then
        EngineSchedule_StatusClass = QC_PRICED
    ElseIf status >= QS_SALE_RANGE And status <= QS_TAKEOVER_ORDER Then
        EngineSchedule_StatusClass = QC_VALUE_ERROR
    ElseIf status >= QS_REVIEW_CUBIC And status <= QS_REVIEW_MISSOURI_AT_PAR Then
        EngineSchedule_StatusClass = QC_NEEDS_REVIEW
    ElseIf status = QS_NOT_PORTED Or status = QS_SIGNED_ZERO Then
        EngineSchedule_StatusClass = QC_VBA_ONLY
    Else
        Fault "A quote status that is not one of the kernel's."
    End If
End Function

' Note one change ahead in the trace.
' Rule: a schedule answers with the distance to its next rule change.
' Source: record:schedule-format
Private Sub NoteChange(ByVal distance As Double, ByVal rule As Long, ByVal jump As Boolean, ByVal owner As Long)
    If mChTotal >= CHANGE_LIMIT Then Fault "A quote noted more changes than the kernel holds."
    mChTotal = mChTotal + 1
    mChDistance(mChTotal) = distance
    mChRule(mChTotal) = rule
    mChJump(mChTotal) = jump
    mChOwner(mChTotal) = owner
End Sub

' a or b: the larger for want 1, the smaller for -1; note where they cross.
' Rule: every min and max of two amounts that move with the draw registers its own switch point.
' Source: record:schedule-format
' Python: risk_engine.schedule:_extreme
Public Function Extreme(ByVal rule As Long, ByVal a As Long, ByVal b As Long, ByVal want As Long) As Long
    Dim v As Double
    Dim s As Double
    Dim q As Double
    Dim t As Double
    Dim at As Double
    Dim crossing As Double
    Dim found As Boolean
    v = mV(a) - mV(b)
    s = mS(a) - mS(b)
    q = mQ(a) - mQ(b)
    ' The standing of v + s*t + q*t*t, in place: this is the most used step of a traced quote (Standing; its sign is schedule._sign).
    t = CDbl(mSide) * mT0
    at = v + s * t + (q * t) * t
    If at = 0 Then at = CDbl(mSide) * (s + (2 * q) * t)
    If at = 0 Then at = q
    If at = 0 Then
        Extreme = a
        Exit Function
    End If
    s = CDbl(mSide) * s
    If q <> 0 Then
        crossing = FirstRootAfter(v, s, q, mT0, found)
    ElseIf s <> 0 Then
        crossing = -v / s
        found = (crossing > mT0)
    End If
    If found Then NoteChange crossing, rule, False, OWNER_NONE
    If (at > 0) = (want > 0) Then
        Extreme = a
    Else
        Extreme = b
    End If
End Function

' The larger of two values. In Python: schedule.max2, or max() of the values in plain mode (the first on a tie).
' Rule: a max registers its own switch point; at one point the first argument wins a tie.
' Source: record:schedule-format, record:vba-port-rules
' Python: risk_engine.schedule:max2
Public Function Max2(ByVal rule As Long, ByVal a As Long, ByVal b As Long) As Long
    If mPlain Then
        ' A slot is never written again, so the larger one stands for its own value.
        If mV(b) > mV(a) Then
            Max2 = b
        Else
            Max2 = a
        End If
    Else
        Max2 = Extreme(rule, a, b, WANT_LARGER)
    End If
End Function

' The smaller of two values. In Python: schedule.min2, or min() of the values in plain mode (the first on a tie).
' Rule: a min registers its own switch point; at one point the first argument wins a tie.
' Source: record:schedule-format, record:vba-port-rules
' Python: risk_engine.schedule:min2
Public Function Min2(ByVal rule As Long, ByVal a As Long, ByVal b As Long) As Long
    If mPlain Then
        If mV(b) < mV(a) Then
            Min2 = b
        Else
            Min2 = a
        End If
    Else
        Min2 = Extreme(rule, a, b, WANT_SMALLER)
    End If
End Function

' Forget every schedule. Called once a year, before its schedules are built.
' Rule: law is indexed to each year, so each year has schedules of its own.
' Source: record:engine-modules
Public Sub EngineSchedule_ClearSchedules()
    EngineFunding_RevokeAnnual
    ' No sealed quote owns the store while the next set of schedules is being constructed.
    mSealSchTotal = -1
    mSchTotal = 0
    mKnotTotal = 0
    mPieceTotal = 0
End Sub

' Start a schedule of knotCount knots for the rule; its knots, pieces and anchors are set next.
' Rule: a schedule has one piece more than it has knots.
' Source: record:schedule-format
Public Function SchBegin(ByVal rule As Long, ByVal knotCount As Long, ByVal anchored As Boolean) As Long
    Dim needed As Long
    Dim j As Long
    If mSealSchTotal >= 0 Then EngineFunding_RevokeAnnual
    If mSchTotal >= SCHEDULE_LIMIT Or knotCount < 0 Then Fault "Invalid schedule count."
    ' The piece count includes one extra row per schedule and bounds the knot count.
    If knotCount >= 2147483647 - mPieceTotal Then Fault "Invalid schedule count."
    needed = mPieceTotal + knotCount + 1
    If needed > mBandCapacity Then
        ReDim Preserve mKnot(1 To needed)
        ReDim Preserve mKnotOwner(1 To needed)
        ReDim Preserve mPieceA(1 To needed)
        ReDim Preserve mPieceB(1 To needed)
        ReDim Preserve mAnchor(1 To needed)
        mBandCapacity = needed
    End If
    mSchTotal = mSchTotal + 1
    For j = 1 To 6
        mCa(mSchTotal, j) = 0
    Next j
    mSchRule(mSchTotal) = rule
    mSchKnotFirst(mSchTotal) = mKnotTotal + 1
    mSchKnotCount(mSchTotal) = knotCount
    mSchPieceFirst(mSchTotal) = mPieceTotal + 1
    mSchAnchored(mSchTotal) = anchored
    mKnotTotal = mKnotTotal + knotCount
    mPieceTotal = mPieceTotal + knotCount + 1
    SchBegin = mSchTotal
End Function

' Set knot k (1-based) of a schedule and the piece that owns it.
' Rule: each knot says whether the value exactly at it belongs to the left or the right piece.
' Source: record:schedule-format
Public Sub SchKnot(ByVal sch As Long, ByVal k As Long, ByVal x As Double, ByVal owner As Long)
    If mSealSchTotal >= 0 Then EngineFunding_RevokeAnnual
    mKnot(mSchKnotFirst(sch) + k - 1) = x
    mKnotOwner(mSchKnotFirst(sch) + k - 1) = owner
End Sub

' Write a schedule's knots, owners, intercepts and slopes, and its anchors when anchorAt is not 0, from a facts vector:
' each argument is the place of its first number. The caller has checked the numbers.
' Rule: the wire order of a schedule is knots, intercepts, slopes, owners, anchor flag, anchors (EngineStatePolicy).
' Source: record:s3-one-state-form
Public Sub SchFill(ByVal sch As Long, ByVal knotTotal As Long, ByRef values() As Double, ByVal knotAt As Long, _
                   ByVal pieceAt As Long, ByVal slopeAt As Long, ByVal ownerAt As Long, ByVal anchorAt As Long)
    Dim k As Long
    Dim first As Long
    If mSealSchTotal >= 0 Then EngineFunding_RevokeAnnual
    first = mSchKnotFirst(sch)
    For k = 0 To knotTotal - 1
        mKnot(first + k) = values(knotAt + k)
        mKnotOwner(first + k) = CLng(values(ownerAt + k))
    Next k
    first = mSchPieceFirst(sch)
    For k = 0 To knotTotal
        mPieceA(first + k) = values(pieceAt + k)
        mPieceB(first + k) = values(slopeAt + k)
        If anchorAt > 0 Then mAnchor(first + k) = values(anchorAt + k)
    Next k
End Sub

' Write the knots and pieces of a tax chart: band k starts at bandFloors(k) and is bases(k) + (x - floor) * rates(k).
' Rule: the band that starts at a knot owns it.
' Source: record:s3-one-state-form
Public Sub SchChart(ByVal sch As Long, ByVal itemCount As Long, ByRef bandFloors() As Double, ByRef rates() As Double, _
                    ByRef bases() As Double)
    Dim k As Long
    If mSealSchTotal >= 0 Then EngineFunding_RevokeAnnual
    For k = 1 To itemCount - 1
        mKnot(mSchKnotFirst(sch) + k - 1) = bandFloors(k + 1)
        mKnotOwner(mSchKnotFirst(sch) + k - 1) = OWNER_RIGHT
    Next k
    For k = 1 To itemCount
        mPieceA(mSchPieceFirst(sch) + k - 1) = bases(k) - bandFloors(k) * rates(k)
        mPieceB(mSchPieceFirst(sch) + k - 1) = rates(k)
    Next k
End Sub

' Set piece p (0-based, as in Python) of a schedule: a + b * (measure - anchor).
' Rule: on each piece the rule is a line of its measure.
' Source: record:schedule-format
Public Sub SchPiece(ByVal sch As Long, ByVal p As Long, ByVal a As Double, ByVal b As Double)
    ' Even a sign change at zero can alter a later quote while comparing equal.
    If mSealSchTotal >= 0 Then EngineFunding_RevokeAnnual
    mPieceA(mSchPieceFirst(sch) + p) = a
    mPieceB(mSchPieceFirst(sch) + p) = b
End Sub

' Both the policy writer and quote reader validate the formula before sizing or looking up a step.
' The count is integral through 2^53 inclusive, the same exact binary64 bound as EngineLegal.
' Check the extremes of each monotone expression. A host arithmetic overflow is a domain fault.
' Rule: reject nonfinite arithmetic and inexact index domains before storing a forecast.
' Source: record:vba-port-rules
Public Function EngineSchedule_CaCount(ByVal first As Double, ByVal interval As Double, ByVal credit As Double, _
                                       ByVal reduction As Double, ByVal people As Double) As Double
    Dim steps As Double
    Dim limit As Double
    If mCaFiniteBound = 0 Then mCaFiniteBound = EngineMath_LargestDouble()
    limit = mCaFiniteBound
    On Error GoTo NumericFault
    If Not (Abs(first) <= limit And Abs(interval) <= limit And Abs(credit) <= limit And _
            Abs(reduction) <= limit And Abs(people) <= limit) Then GoTo NumericFault
    If first <> Int(first) Or interval <> Int(interval) Or interval <= 0 Or reduction < 0 Then GoTo NumericFault
    If reduction > 0 And credit > 0 Then steps = -Int(-(credit / reduction))
    If Not (steps >= 0 And steps <= EngineLegal_Constant(6)) Then GoTo NumericFault
    If credit > 0 Then
        If Not (Abs(people * credit) <= limit) Then GoTo NumericFault
    End If
    If steps > 0 Then
        If Not (Abs(first + (steps - 1) * interval + 0.5) <= limit) Then GoTo NumericFault
        If Not (Abs(reduction * steps) <= limit) Then GoTo NumericFault
    End If
    EngineSchedule_CaCount = steps
    Exit Function
NumericFault:
    On Error GoTo 0
    Fault "CaliforniaExemptionSteps: the forecast schedule cannot be represented."
End Function

' Keep only the six validated scalars. No logical knot count ever sizes an array.
' Rule: the compact wire count must equal the count independently derived from the facts.
' Source: record:parity-contract
Public Sub EngineSchedule_CaLoad(ByRef values() As Double, ByVal at As Long)
    Dim steps As Double
    Dim sch As Long
    Dim j As Long
    steps = EngineSchedule_CaCount(values(at + 1), values(at + 2), values(at + 3), values(at + 4), values(at + 5))
    If steps <= CA_DENSE_KNOTS Or values(at) <> steps Then Fault "Wrong California exemption step count."
    sch = SchBegin(RULE_CALIFORNIA_EXEMPTION_STEPS, 0, False)
    SchPiece sch, 0, 0, 0
    For j = 1 To 6
        mCa(sch, j) = values(at + j - 1)
    Next j
End Sub

' The number of knots of a schedule.
' Rule: the knots are the values of the measure where the rule changes.
' Source: record:schedule-format
Public Function SchKnotCount(ByVal sch As Long) As Double
    SchKnotCount = mSchKnotCount(sch)
    If mCa(sch, 1) > 0 Then SchKnotCount = mCa(sch, 1)
End Function

' Knot k (1-based) of a schedule.
' Rule: knot k of the California credit is at the threshold plus k - 1 intervals plus 0.50 dollars.
' Source: record:jump-sources
Public Function SchKnotAt(ByVal sch As Long, ByVal k As Double) As Double
    If mCa(sch, 1) > 0 Then
        SchKnotAt = mCa(sch, 2) + (k - 1) * mCa(sch, 3) + 0.5
    Else
        SchKnotAt = mKnot(mSchKnotFirst(sch) + CLng(k) - 1)
    End If
End Function

' The rule code of a schedule.
' Rule: each knot has its own rule name, so two knots at one place stay apart.
' Source: record:jump-sources
Public Function SchRule(ByVal sch As Long) As Long
    SchRule = mSchRule(sch)
End Function

' Piece p (0-based) of a schedule at the measure x.
' Rule: a chart band is read from its floor, as base + rate * (amount - floor).
' Source: record:s3-one-state-form
' Python: risk_engine.schedule:Schedule.piece_value
Public Function SchPieceValue(ByVal sch As Long, ByVal p As Double, ByVal x As Double) As Double
    Dim at As Long
    Dim amount As Double
    If mCa(sch, 1) > 0 Then
        amount = mCa(sch, 4) - mCa(sch, 5) * p
        If amount <= 0 Then amount = 0
        SchPieceValue = mCa(sch, 6) * amount + 0# * x
        Exit Function
    End If
    at = mSchPieceFirst(sch) + CLng(p)
    If mSchAnchored(sch) Then
        SchPieceValue = mPieceA(at) + mPieceB(at) * (x - mAnchor(at))
    Else
        SchPieceValue = mPieceA(at) + mPieceB(at) * x
    End If
End Function

' The index of the piece that owns the measure x. In Python: Schedule.piece_at (bisect_left, then the
' knots equal to x that the piece above owns).
' Rule: the inclusive side of a knot decides which piece owns the value exactly at it.
' Source: record:schedule-format
' Python: risk_engine.schedule:Schedule.piece_at
Public Function SchPieceAt(ByVal sch As Long, ByVal x As Double) As Double
    Dim index As Long
    Dim first As Long
    Dim knotTotal As Long
    If mCa(sch, 1) > 0 Then
        SchPieceAt = CaBound(sch, x, True, 0)
        Exit Function
    End If
    first = mSchKnotFirst(sch)
    knotTotal = mSchKnotCount(sch)
    index = 0
    Do While index < knotTotal
        If mKnot(first + index) >= x Then Exit Do
        index = index + 1
    Loop
    Do While index < knotTotal
        If mKnot(first + index) <> x Or mKnotOwner(first + index) <> OWNER_RIGHT Then Exit Do
        index = index + 1
    Loop
    SchPieceAt = index
End Function

' The rule's value at the measure x.
' Rule: the value at a point is that of the piece that owns the point.
' Source: record:schedule-format
' Python: risk_engine.schedule:Schedule.value_at
Public Function SchValueAt(ByVal sch As Long, ByVal x As Double) As Double
    Dim index As Long
    Dim first As Long
    Dim last As Long
    If mCa(sch, 1) > 0 Then
        SchValueAt = SchPieceValue(sch, SchPieceAt(sch, x), x)
        Exit Function
    End If
    ' The owning piece (SchPieceAt) and its value (SchPieceValue), in place.
    first = mSchKnotFirst(sch)
    last = first + mSchKnotCount(sch) - 1
    index = first
    Do While index <= last
        If mKnot(index) >= x Then Exit Do
        index = index + 1
    Loop
    Do While index <= last
        If mKnot(index) <> x Or mKnotOwner(index) <> OWNER_RIGHT Then Exit Do
        index = index + 1
    Loop
    index = mSchPieceFirst(sch) + index - first
    If mSchAnchored(sch) Then
        SchValueAt = mPieceA(index) + mPieceB(index) * (x - mAnchor(index))
    Else
        SchValueAt = mPieceA(index) + mPieceB(index) * x
    End If
End Function

' Whether the value jumps at knot k (1-based) by more than JUMP.
' Rule: a knot is a jump where its two pieces differ by more than 1e-6.
' Source: record:schedule-format
' Python: risk_engine.schedule:Schedule.jumps
Private Function SchJumps(ByVal sch As Long, ByVal k As Double) As Boolean
    Dim knot As Double
    Dim at As Long
    If mCa(sch, 1) > 0 Then
        knot = SchKnotAt(sch, k)
        SchJumps = Abs(SchPieceValue(sch, k, knot) - SchPieceValue(sch, k - 1, knot)) > mJump
        Exit Function
    End If
    ' The two pieces of a stored knot, read in place (SchPieceValue).
    knot = mKnot(mSchKnotFirst(sch) + CLng(k) - 1)
    at = mSchPieceFirst(sch) + CLng(k)
    If mSchAnchored(sch) Then
        SchJumps = Abs((mPieceA(at) + mPieceB(at) * (knot - mAnchor(at))) - _
                       (mPieceA(at - 1) + mPieceB(at - 1) * (knot - mAnchor(at - 1)))) > mJump
    Else
        SchJumps = Abs((mPieceA(at) + mPieceB(at) * knot) - (mPieceA(at - 1) + mPieceB(at - 1) * knot)) > mJump
    End If
End Function

' Count the prefix below a point (or at the point when requested). For a direct local lookup
' compare with the same Standing terms as ChoosePiece on a constant denominator of one.
' The half-open search never adds one to the final count, including at 2^53.
' Rule: use the original direct-measure predicate and right owner, including coincident knots.
' Source: record:the-walk-in-vba
Private Function CaBound(ByVal sch As Long, ByVal point As Double, ByVal includeEqual As Boolean, _
                         ByVal slot As Long) As Double
    Dim lo As Double
    Dim hi As Double
    Dim middle As Double
    Dim knot As Double
    Dim passed As Boolean
    hi = mCa(sch, 1)
    Do While lo < hi
        middle = lo + Int((hi - lo) * 0.5)
        knot = SchKnotAt(sch, middle + 1)
        If slot = 0 Then
            passed = knot < point Or (includeEqual And knot = point)
        Else
            passed = Standing(mV(slot) - knot, mS(slot) - knot * 0#, mQ(slot) - knot * 0#) >= 0
        End If
        If passed Then
            lo = middle + 1
        Else
            hi = middle
        End If
    Loop
    CaBound = lo
End Function

' Equal knots have the same distance but may have different jump flags. Record all of them
' in schedule order, only when a root exists, and check the shared trace capacity first.
' Rule: the trace retains each crossing, in knot order, at the original distance.
' Source: record:the-walk-in-vba
Private Sub CaChanges(ByVal sch As Long, ByVal slot As Long, ByVal knot As Double)
    Dim found As Boolean
    Dim crossing As Double
    Dim lo As Double
    Dim hi As Double
    crossing = FirstRootAfter(mV(slot) - knot, CDbl(mSide) * (mS(slot) - knot * 0#), _
                              mQ(slot) - knot * 0#, mT0, found)
    If Not found Then Exit Sub
    lo = CaBound(sch, knot, False, 0)
    hi = CaBound(sch, knot, True, 0)
    If hi - lo > CHANGE_LIMIT - mChTotal Then Fault "A quote noted more changes than the kernel holds."
    Do While lo < hi
        lo = lo + 1
        NoteChange crossing, mSchRule(sch), SchJumps(sch, lo), OWNER_RIGHT
    Loop
End Sub

' Choose the piece for the ratio num / den and note the knots on either side of it.
' Rule: a knot is mapped into draw space only on the piece the walk is standing on.
' Source: record:schedule-format
' Python: risk_engine.schedule:_piece
Private Function ChoosePiece(ByVal sch As Long, ByVal num As Long, ByVal den As Long) As Long
    Dim index As Long
    Dim k As Long
    Dim knot As Double
    Dim first As Long
    Dim knotTotal As Long
    Dim v As Double
    Dim s As Double
    Dim q As Double
    Dim t As Double
    Dim at As Double
    Dim lowBound As Double
    Dim highBound As Double
    Dim hasLow As Boolean
    Dim hasHigh As Boolean
    Dim crossing As Double
    Dim found As Boolean
    first = mSchKnotFirst(sch)
    knotTotal = mSchKnotCount(sch)
    t = CDbl(mSide) * mT0
    index = 0
    For k = 1 To knotTotal
        knot = mKnot(first + k - 1)
        ' The standing of num - knot * den, in place (Standing).
        s = mS(num) - knot * mS(den)
        q = mQ(num) - knot * mQ(den)
        at = mV(num) - knot * mV(den) + s * t + (q * t) * t
        If at = 0 Then at = CDbl(mSide) * (s + (2 * q) * t)
        If at = 0 Then at = q
        If at > 0 Then
            index = index + 1
        ElseIf at = 0 And mKnotOwner(first + k - 1) = OWNER_RIGHT Then
            index = index + 1
        End If
    Next k
    If index >= 1 Then
        hasLow = True
        lowBound = mKnot(first + index - 1)
    End If
    If index < knotTotal Then
        hasHigh = True
        highBound = mKnot(first + index)
    End If
    For k = 1 To knotTotal
        knot = mKnot(first + k - 1)
        If (hasLow And knot = lowBound) Or (hasHigh And knot = highBound) Then
            v = mV(num) - knot * mV(den)
            s = CDbl(mSide) * (mS(num) - knot * mS(den))
            q = mQ(num) - knot * mQ(den)
            found = False
            If q <> 0 Then
                crossing = FirstRootAfter(v, s, q, mT0, found)
            ElseIf s <> 0 Then
                crossing = -v / s
                found = (crossing > mT0)
            End If
            If found Then NoteChange crossing, mSchRule(sch), SchJumps(sch, k), mKnotOwner(first + k - 1)
        End If
    Next k
    ChoosePiece = index
End Function

' The schedule's value on the local measure x, noting its next knot. In Python: schedule.lookup,
' or Schedule.value_at in plain mode.
' Rule: the answer is the piece just past the draw, and the distance to its next knot is noted.
' Source: record:schedule-format
' Python: risk_engine.schedule:lookup
Public Function Lookup(ByVal sch As Long, ByVal x As Long) As Long
    Dim index As Long
    Dim piece As Double
    Dim b As Double
    If mPlain Then
        Lookup = LConst(SchValueAt(sch, mV(x)))
        Exit Function
    End If
    If mCa(sch, 1) > 0 Then
        piece = CaBound(sch, 0, True, x)
        If piece > 0 Then CaChanges sch, x, SchKnotAt(sch, piece)
        If piece < mCa(sch, 1) Then CaChanges sch, x, SchKnotAt(sch, piece + 1)
        Lookup = LNew(SchPieceValue(sch, piece, mV(x)), 0# * mS(x), 0# * mQ(x))
        Exit Function
    End If
    index = mSchPieceFirst(sch) + ChoosePiece(sch, x, SLOT_ONE)
    b = mPieceB(index)
    If mUsed >= SLOT_LIMIT Then SlotsFull
    mUsed = mUsed + 1
    ' The piece's value at the measure, in place (SchPieceValue).
    If mSchAnchored(sch) Then
        mV(mUsed) = mPieceA(index) + b * (mV(x) - mAnchor(index))
    Else
        mV(mUsed) = mPieceA(index) + b * mV(x)
    End If
    mS(mUsed) = b * mS(x)
    mQ(mUsed) = b * mQ(x)
    Lookup = mUsed
End Function

' Whether a denominator is not below zero at the position and is above it T0 past, where a piece is chosen.
' Rule: only a ratio with such a denominator is read; a couple with no income above zero has nothing to split.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.schedule:above_zero
Public Function AboveZero(ByVal den As Long) As Boolean
    Dim t As Double
    t = CDbl(mSide) * mT0
    AboveZero = Not (mV(den) < 0 Or mV(den) + mS(den) * t + (mQ(den) * t) * t <= 0)
End Function

' The schedule on the ratio num / den; a crossing is a root of num - knot * den.
' Rule: a rule on a ratio changes where the numerator meets a knot times the denominator.
' Source: record:schedule-format
' Python: risk_engine.schedule:ratio_lookup
Public Function RatioLookup(ByVal sch As Long, ByVal num As Long, ByVal den As Long) As Long
    Dim index As Long
    Dim a As Double
    Dim b As Double
    If Not AboveZero(den) Then
        EngineSchedule_Refuse QS_REVIEW_RATIO_DENOMINATOR
        RatioLookup = LConst(0)
        Exit Function
    End If
    index = ChoosePiece(sch, num, den)
    a = mPieceA(mSchPieceFirst(sch) + index)
    b = mPieceB(mSchPieceFirst(sch) + index)
    If b = 0 Then
        RatioLookup = LNew(a, 0, 0)
        Exit Function
    End If
    If mS(den) <> 0 Or mQ(den) <> 0 Then
        EngineSchedule_Refuse QS_REVIEW_MOVING_RATIO
        RatioLookup = LConst(0)
        Exit Function
    End If
    If mV(den) = 0 Then
        EngineSchedule_Refuse QS_REVIEW_RATIO_DENOMINATOR
        RatioLookup = LConst(0)
        Exit Function
    End If
    RatioLookup = LNew(SchPieceValue(sch, index, mV(num) / mV(den)), b * (mS(num) / mV(den)), b * (mQ(num) / mV(den)))
End Function

' Mark the quote's piece as quadratic or not. In Python: Trace.quadratic.
' Rule: a piece is quadratic only where a registered rule makes it so.
' Source: record:schedule-format
Public Sub EngineSchedule_SetQuadratic(ByVal quadratic As Boolean)
    mQuadratic = quadratic
End Sub

' The quadratic flag of the quote.
' Rule: a quadratic piece is solved with both roots, so the walk must know of it.
' Source: record:schedule-format
Public Function EngineSchedule_Quadratic() As Boolean
    EngineSchedule_Quadratic = mQuadratic
End Function

' Keep a copy of the schedule store as the year's load left it (invariant I6: a quote reads the
' schedules and never writes them). EngineSchedule_Unchanged compares the store with it.
' Rule: a quote is a pure function: it reads the year's schedules and never writes them.
' Source: record:engine-modules
Public Sub EngineSchedule_Seal()
    Dim k As Long
    Dim j As Long
    EngineFunding_RevokeAnnual
    If mPieceTotal > mSealCapacity Then
        ReDim mSealKnot(1 To mPieceTotal, 1 To 2)
        ReDim mSealPiece(1 To mPieceTotal, 1 To 3)
        mSealCapacity = mPieceTotal
    End If
    mSealSchTotal = mSchTotal
    mSealKnotTotal = mKnotTotal
    mSealPieceTotal = mPieceTotal
    For k = 1 To mSchTotal
        For j = 1 To 6
            mSealCa(k, j) = mCa(k, j)
        Next j
        mSealSch(k, 1) = mSchRule(k)
        mSealSch(k, 2) = mSchKnotFirst(k)
        mSealSch(k, 3) = mSchKnotCount(k)
        mSealSch(k, 4) = mSchPieceFirst(k)
        If mSchAnchored(k) Then mSealSch(k, 5) = 1 Else mSealSch(k, 5) = 0
    Next k
    For k = 1 To mKnotTotal
        mSealKnot(k, 1) = mKnot(k)
        mSealKnot(k, 2) = mKnotOwner(k)
    Next k
    For k = 1 To mPieceTotal
        mSealPiece(k, 1) = mPieceA(k)
        mSealPiece(k, 2) = mPieceB(k)
        mSealPiece(k, 3) = mAnchor(k)
    Next k
End Sub

' Whether the schedule store still equals the copy EngineSchedule_Seal kept: every count, rule,
' knot, owner, piece and anchor. Compared with =, so a zero whose sign changed is not seen.
' Rule: a quote is a pure function: it reads the year's schedules and never writes them.
' Source: record:engine-modules
Public Function EngineSchedule_Unchanged() As Boolean
    Dim k As Long
    Dim j As Long
    Dim anchored As Double
    EngineSchedule_Unchanged = False
    If mSealSchTotal <> mSchTotal Or mSealKnotTotal <> mKnotTotal Or mSealPieceTotal <> mPieceTotal Then Exit Function
    For k = 1 To mSchTotal
        For j = 1 To 6
            If mSealCa(k, j) <> mCa(k, j) Then Exit Function
        Next j
        If mSchAnchored(k) Then anchored = 1 Else anchored = 0
        If mSealSch(k, 1) <> mSchRule(k) Or mSealSch(k, 2) <> mSchKnotFirst(k) Or mSealSch(k, 3) <> mSchKnotCount(k) _
            Or mSealSch(k, 4) <> mSchPieceFirst(k) Or mSealSch(k, 5) <> anchored Then Exit Function
    Next k
    For k = 1 To mKnotTotal
        If mSealKnot(k, 1) <> mKnot(k) Or mSealKnot(k, 2) <> mKnotOwner(k) Then Exit Function
    Next k
    For k = 1 To mPieceTotal
        If mSealPiece(k, 1) <> mPieceA(k) Or mSealPiece(k, 2) <> mPieceB(k) Or mSealPiece(k, 3) <> mAnchor(k) Then Exit Function
    Next k
    EngineSchedule_Unchanged = True
End Function

' The distance to the nearest change, BIG when there is none. In Python: Trace.nearest (first part).
' Rule: with no change ahead the distance is a large finite number, a valid answer.
' Source: record:schedule-format
Public Function EngineSchedule_Nearest() As Double
    Dim k As Long
    Dim distance As Double
    If mChTotal = 0 Then
        EngineSchedule_Nearest = mBig
        Exit Function
    End If
    distance = mChDistance(1)
    For k = 1 To mChTotal
        If mChDistance(k) < distance Then distance = mChDistance(k)
    Next k
    EngineSchedule_Nearest = distance
End Function

' The number of changes noted.
' Rule: a schedule in the draw lists every rule change it saw ahead.
' Source: record:schedule-format
Public Function EngineSchedule_ChangeTotal() As Long
    EngineSchedule_ChangeTotal = mChTotal
End Function

' The distance of change k.
' Rule: the distance to a rule change is in draw space.
' Source: record:schedule-format
Public Function EngineSchedule_ChangeDistance(ByVal k As Long) As Double
    EngineSchedule_ChangeDistance = mChDistance(k)
End Function

' The rule code of change k.
' Rule: two rule changes at one place each keep their own rule name.
' Source: record:jump-sources
Public Function EngineSchedule_ChangeRule(ByVal k As Long) As Long
    EngineSchedule_ChangeRule = mChRule(k)
End Function

' Whether change k is a jump.
' Rule: only the cents beside a jump become legal requests of their own.
' Source: record:schedule-format
Public Function EngineSchedule_ChangeJump(ByVal k As Long) As Boolean
    EngineSchedule_ChangeJump = mChJump(k)
End Function

' The owner code of change k.
' Rule: the inclusive side of a knot goes with the change, so the walk knows which cent belongs.
' Source: record:schedule-format
Public Function EngineSchedule_ChangeOwner(ByVal k As Long) As Long
    EngineSchedule_ChangeOwner = mChOwner(k)
End Function
