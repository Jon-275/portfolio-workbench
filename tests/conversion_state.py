"""Reviewed K8a state owners in the SolveOne call tree. This is a structural guard, not a VBA interpreter."""
from __future__ import annotations

from collections import defaultdict
from functools import lru_cache

from vba_lint import _clauses, _name, _split_top_level, _statements

# Each private value is listed under its initializer, including scratch bounded by a current count.
# Arrays in EngineConversion are caller-owned. Decimal's length gates reuse of each register.
# EngineMath_FSum is outside this tree. It reads only the places of its working array that the same call has written.
# SetLargest, LargestDouble, Built and CaCount memoize machine constants, independent of the household.
OWNERS = {
    'EngineConversion': {},
    'EngineMath': {'EngineMath_LargestDouble': 'mLargest', 'EngineMath_FSum': 'mPartial mPartialTop'},
    'EngineDecimal': {'BWhole': 'mLength mLimb'},
    'EngineFunding': {
        'SetLargest': 'mLargest',
        'EngineFunding_ClearDetail': 'mCanSettle mSettlement mKind',
        'EngineFunding_Begin': 'mEarlier mExact mLayers mLimits mEnd mCode mPasses mConvert mFunded mRequested mLower',
        'EngineFunding_Settle': 'mLast mSelectedDraw',
    },
    'EngineLegal': {
        'Built': 'mBuilt mSmall mNearFloor mCloseBranch mShortcut mLarge mCentLimit',
        'EngineLegal_SetConstants': 'mClose',
        'EngineLegal_Reset': 'mMandatory mCapacity mCount mRoom mPoints',
    },
    'EngineQuote': {
        'EngineQuote_Load': 'mF mFSeal mLoaded mMarketplace mConversion mStateKind mSchOrdinary mSchGains mSchAmt',
        'AllocationFacts': ('mTaxable mTraditional mRoth mMandatory mHeadroom mOpeningTraditional mRequested '
                            'mOrder mBrokerLow mBrokerHigh mTraditionalHigh mCapacity mOrdered'),
        'AccountSchedules': 'mSchBrokerage mSchTraditional mSchRoth',
        'PlainQuote': 'mOut',
        'LocalAt': ('mLocValue mLocV mLocS mLocQ mLocDistance mLocQuadratic mLocChanges '
                    'mLocChDistance mLocChRule mLocChJump mLocChOwner'),
    },
    'EngineSchedule': {
        'EngineSchedule_SetConstants': 'mBig mT0 mJump mNear',
        'EngineSchedule_Reset': 'mUsed mPlain mStatus mSide mChTotal mQuadratic',
        'LNew': 'mV mS mQ',
        'NoteChange': 'mChDistance mChRule mChJump mChOwner',
        'EngineSchedule_CaCount': 'mCaFiniteBound',
        'EngineSchedule_ClearSchedules': 'mSchTotal mKnotTotal mPieceTotal',
        'SchBegin': 'mCa mSchRule mSchKnotFirst mSchKnotCount mSchPieceFirst mSchAnchored mBandCapacity',
        'SchKnot': 'mKnot mKnotOwner',
        'SchPiece': 'mPieceA mPieceB',
        'SchFill': 'mKnot mKnotOwner mPieceA mPieceB mAnchor',
        'SchChart': 'mKnot mKnotOwner mPieceA mPieceB',
        'EngineSchedule_Seal': ('mSealCa mSealCapacity mSealSchTotal mSealKnotTotal mSealPieceTotal '
                                'mSealSch mSealKnot mSealPiece'),
    },
    'EngineState': {
        'EngineState_Bind': 'mScheduleCount',
        'EngineState_PricePoint': ('mPlainAgi mPlainTaxable mPlainCredit mPlainCapital mPlainBefore mPlainTax '
                                   'mPlainPayroll mHasCapital'),
        'EngineState_Measures': ('mSlotAgi mSlotTaxableSs mSlotTraditional mSlotConversion mSlotRealized '
                                 'mSlotCapital mSlotEligible mSlotShare'),
        'Compose': 'mNoteAgi mNoteTaxable mNoteCredit mNoteCapital mNoteBefore mHasTaxableNote mHasCreditNote',
    },
    'EngineWalk': {
        # SetupProjection disables the harness replay. Table facts never feed a real quote.
        'EngineWalk_UseTable': ('mTable mTableDraw mTableSide mTableStatus mTableFirst mTableSize mTableCount '
                                'mTableRoom mTableValues mTableFilled mTableValueRoom mLookupMisses mSignedZero'),
        'EngineWalk_TableFact': 'mTableFacts',
        'EngineWalk_Walk': ('mConvert mMandatory mCapacity mThreshold mNear mPaying mWindowOpen mCounters '
                            'mEnd mEnded mCode mPiece mDetail mDraw mLower mFunded mPending mFollowing '
                            'mJumpAtCapacity mPiecePos mPieceEnd mPieceV mPieceS mPieceQ mPieceCount mPieceRoom '
                            'mPricedDraw mPricedMargin mPricedCount mPricedRoom mTraceDraw mTraceSide mTraceKind '
                            'mTraceCount mTraceRoom'),
        'WalkLocal': 'mHereValue mHereV mHereS mHereQ mHereDistance mHereJump',
        'WalkPass': 'mPendingEnd mPendingPos mPendingV mPendingS mPendingQ',
        'BestFailed': 'mCandidate mCandidateCount mCandidateRoom',
    },
}

# EngineQuote_Load passes these destinations by reference. Marketplace handles are used only
# for the corresponding FPL branch. Verify the receiver writes its output in addition to the call.
BYREF = (
    ('ReadChart', 'mOrdCount mOrdFloor mOrdRate mOrdBase', 'itemCount bandFloors rates bases'),
    ('ReadChart', 'mGainCount mGainFloor mGainRate mGainBase', 'itemCount bandFloors rates bases'),
    ('MarketplaceSchedules', 'mCashFloor mCashCliff mCashBands', 'floorSch cliffSch bandSch'),
    ('MarketplaceSchedules', 'mHomeFloor mHomeCliff mHomeBands', 'floorSch cliffSch bandSch'),
    ('SplitValues', 'mSplitSeal', 'held'),
)

# Required initialization order. Compare tokens so comments, labels in text and line wraps
# cannot supply a missing call. External settings precede the first solve, including in a fresh host.
ORDER = {
    'ParityFunding_LoadRecord': ('SetupProjection folderName', 'LoadProjection folderName , "" , False'),
    'SetupProjection': ('EngineLegal_SetConstants values ( 1 )', 'EngineWalk_UseTable False'),
    'EngineWalk_UseTable': ('mTable = useTable',),
    'EngineConversion_SolveOne': ('flags ( r , j ) = False', 'cvRows ( r , j ) = 0', 'stats ( r , j ) = 0',
                                  'ended = PriceOne ( question , active , request )'),
    'PriceOne': ('EngineFunding_ClearDetail', 'EngineQuote_Load v , UBound ( v )',
                 'ended = EngineFunding_Solve ( True , layers , 4 )'),
    'EngineQuote_Load': ('mLoaded = False', 'mStateKind = - 1', 'Erase mF', 'Erase mOut', 'mF ( k ) = values ( k )', 'EngineSchedule_ClearSchedules',
                         'EngineState_Bind itemCount', 'AllocationFacts', 'AccountSchedules',
                         'EngineSchedule_Seal', 'mLoaded = True'),
    'EngineQuote_Plain': ('EngineSchedule_Reset 1', 'EngineQuote_Plain = PlainQuote ( draw , convert )'),
    'EngineQuote_Local': ('EngineSchedule_Reset 1', 'mLocChanges = 0'),
    'PlainQuote': ('For k = 1 To QO_TOTAL', 'mOut ( k ) = 0', 'Next k'),
    'WalkLocal': ('mHereJump = False', 'WalkLocal = EngineQuote_Local ( draw , mConvert , 1 )',
                  'mHereValue = EngineQuote_LocalValue ( )', 'mHereV = EngineQuote_LocalPiece ( 1 )',
                  'mHereS = EngineQuote_LocalPiece ( 2 )', 'mHereQ = EngineQuote_LocalPiece ( 3 )',
                  'mHereDistance = EngineQuote_LocalDistance ( )'),
    'SchBegin': ('For j = 1 To 6', 'mCa ( mSchTotal , j ) = 0', 'Next j'),
    'EngineSchedule_ClearSchedules': ('mSchTotal = 0', 'mKnotTotal = 0', 'mPieceTotal = 0'),
    'EngineSchedule_Reset': ('mUsed = SLOT_ONE', 'mChTotal = 0', 'mQuadratic = False', 'mStatus = QS_PRICED'),
    'EngineFunding_Solve': ('If EngineFunding_Begin ( exact , limits , layers ) = 0 Then',
                            'Do While EngineFunding_NextPass ( )', 'EngineFunding_Settle'),
    'EngineFunding_ClearDetail': ('mCanSettle = False', 'mSettlement = SETTLEMENT_NONE', 'mKind = 0'),
    'EngineFunding_Begin': ('EngineFunding_ClearDetail', 'For k = 1 To 15', 'mEarlier ( k ) = 0',
                            'Next k', 'mExact = exact',
                            'mPasses = 0', 'mConvert = False', 'mFunded = False'),
    'EngineFunding_NextPass': ('EngineFunding_ClearDetail', 'ended = EngineWalk_Walk ( mConvert , mLimits , mLayers )'),
    'EngineWalk_Walk': ('mEnded = False', 'mPending = False', 'mPieceCount = 0', 'mCounters ( k ) = 0',
                        'mPricedCount = 0', 'mTraceCount = 0', 'EngineLegal_Reset mMandatory , mCapacity', 'WalkPass'),
    'EngineLegal_Reset': ('mCount = 0',),
    'BWhole': ('mLength ( r ) = 0', 'Do While x > 0'),
}

Proc = tuple[str, str]
Scan = tuple[set[str], dict[str, list[list[str]]], set[str], dict[str, set[str]]]


@lru_cache(maxsize=64)
def _scan(source: str) -> Scan:
    """Use the project's VBA tokenizer, retaining procedure visibility, declarations and direct writes."""
    variables: set[str] = set()
    bodies = {}
    exports = set()
    writes: dict[str, set[str]] = defaultdict(set)
    cur = None
    for line in _statements(source):
        words = [(_name(t) if t.kind == 'ident' else '""' if t.kind == 'string' else t.text) for t in line]
        first = words[0]
        if first == 'static' or words[:2] == ['private', 'static'] or words[:2] == ['public', 'static']:
            raise ValueError('Unreviewed static state ' + ' '.join(t.text for t in line))
        if cur is None:
            start = int(first in ('private', 'public'))
            if words[start] in ('sub', 'function'):
                cur = words[start + 1]
                bodies[cur] = [words]
                for var in variables:
                    if var.lower() in words[start + 2:]:
                        raise ValueError(f'Parameter shadows {var} in {cur}')
                if first != 'private':
                    exports.add(cur)
            elif first in ('private', 'public', 'dim', 'global') and words[1] != 'const':
                variables.update(part[0].text for part in _split_top_level(line[1:]))
        elif words[:2] in (['end', 'function'], ['end', 'sub']):
            cur = None
        else:
            if first == 'dim':
                locals_ = {_name(part[0]) for part in _split_top_level(line[1:])}
                for var in variables:
                    if var.lower() in locals_:
                        raise ValueError(f'Local shadows {var} in {cur}')
            bodies[cur].append(words)
            for clause in _clauses(line):
                terms = [_name(t) for t in clause]
                if terms[0] == 'redim':
                    writes[cur].add(terms[2 if terms[1] == 'preserve' else 1])
                elif len(terms) > 1 and (terms[1] == '=' or (terms[1] == '(' and '=' in terms)):
                    writes[cur].add(terms[0])
    return variables, bodies, exports, writes


def _closure(scans: dict[str, Scan], *roots: Proc) -> set[Proc]:
    """Follow private and public names using the direct-call restriction of this kernel."""
    public = {p: (m, p) for m, (_, _, names, _) in scans.items() for p in names}
    pending = list(roots)
    seen: set[Proc] = set()
    while pending:
        module, proc = pending.pop()
        if (module, proc) in seen:
            continue
        seen.add((module, proc))
        bodies = scans[module][1]
        for line in bodies[proc][1:]:
            for word in line:
                if word in bodies:
                    pending.append((module, word))
                elif word in public:
                    pending.append(public[word])
    return seen


def _check_table_calls(scans: dict[str, Scan]) -> None:
    """Only SetupProjection may touch replay mode on a reachable conversion route."""
    roots = (('ParityFunding', 'parityfunding_loadrecord'), ('ParityConversion', 'parityconversion_run'))
    calls = [(module, proc, line) for module, proc in _closure(scans, *roots)
             for line in scans[module][1][proc][1:] if 'enginewalk_usetable' in line]
    if calls != [('ParityFunding', 'setupprojection', ['enginewalk_usetable', 'false'])]:
        raise ValueError(f'Only SetupProjection may call EngineWalk_UseTable False: {calls}')


def check_fresh(patched: dict[str, str]) -> None:
    """Exclude any earlier pricing via the helpers that prepare a fresh standalone call."""
    solve = '        EngineConversion_SolveOne question, active, pairs(k + 1), r, cvRows, flags, stats'
    if patched['ParityConversion'].count(solve) != 1:
        raise ValueError('Expected one standalone SolveOne call site.')
    scans = {m: _scan(s.replace(solve, '') if m == 'ParityConversion' else s) for m, s in patched.items()}
    _check_table_calls(scans)
    for module, proc in _closure(scans, ('ParityFunding', 'parityfunding_loadrecord'),
                                  ('ParityConversion', 'standalone')):
        if module == 'EngineConversion' or proc in ('enginekernel_project', 'enginefunding_solve',
                                                     'enginequote_load', 'enginewalk_walk'):
            raise ValueError(f'Fresh-call setup reaches {module}.{proc}')


def _check_direct_reads(scans: dict[str, Scan], seen: set[Proc]) -> None:
    """Storage read with its module in front makes no call, so its module must be under review by name."""
    modules = {m.lower(): m for m in scans}
    for module, proc in sorted(seen):
        for line in scans[module][1][proc]:
            for at, word in enumerate(line[:-2]):
                if word in modules and line[at + 1] == '.':
                    owner, name = modules[word], line[at + 2]
                    if owner not in OWNERS or name not in {v.lower() for v in scans[owner][0]} | scans[owner][2]:
                        raise ValueError(f'{module}.{proc} reads {owner}.{name} outside the reviewed state')


def check(modules: dict[str, str]) -> tuple[int, int]:
    """Walk public and same-module private calls, then require exact owners and reset boundaries."""
    scans = {m: _scan(s) for m, s in modules.items()}
    seen = _closure(scans, ('EngineConversion', 'engineconversion_solveone'))
    reached = {m for m, _ in seen}
    if reached != OWNERS.keys():
        raise ValueError(f'SolveOne module drift: {sorted(reached ^ OWNERS.keys())}')
    _check_direct_reads(scans, seen)
    for name, order in ORDER.items():
        candidates = [body for _, bodies, _, _ in scans.values() for p, body in bodies.items() if p == name.lower()]
        if len(candidates) != 1:
            raise ValueError(f'Missing or ambiguous state boundary {name}')
        actual = iter(' '.join(line) for line in candidates[0])
        for step in order:
            if step.lower() not in actual:
                raise ValueError(f'{name} missing or reordered {step}')
    _check_table_calls(scans)
    table = [p for p, lines in scans['EngineWalk'][1].items() for line in lines if line[:2] == ['mtable', '=']]
    if table != ['enginewalk_usetable'] or ('EngineWalk', 'enginewalk_usetable') in seen:
        raise ValueError('mTable must stay disabled throughout SolveOne')
    for module, rules in OWNERS.items():
        variables, bodies, _, writes = scans[module]
        assigned = set()
        for owner, names in rules.items():
            if (module, owner.lower()) not in seen and owner not in (
                    'EngineWalk_UseTable', 'EngineWalk_TableFact', 'EngineLegal_SetConstants', 'EngineMath_FSum'):
                raise ValueError(f'Unreached {owner} for {names}')
            for name in names.split():
                if name.lower() not in writes.get(owner.lower(), ()):
                    raise ValueError(f'{module}.{name} initializer {owner} missing')
                assigned.add(name)
        if module == 'EngineQuote':
            for owner, slots, params in BYREF:
                arguments = ' , '.join(slots.lower().split())
                if not any(owner.lower() in line and arguments in ' '.join(line)
                           for line in bodies['enginequote_load']):
                    raise ValueError(f'Missing {owner} for {slots}')
                for name, param in zip(slots.split(), params.split(), strict=True):
                    signature = bodies[owner.lower()][0]
                    if (param.lower() not in writes.get(owner.lower(), ()) or param.lower() not in signature or
                            signature[signature.index(param.lower()) - 1] != 'byref'):
                        raise ValueError(f'{module}.{name} missing {owner}.{param}')
                    assigned.add(name)
        if variables != assigned:
            raise ValueError(f'{module} unaccounted state: {sorted(variables ^ assigned)}')
    return len(seen), sum(len(scans[m][0]) for m in reached)
