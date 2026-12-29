"""Guard exact harness requests before integer conversion, allocation and indexing."""

from __future__ import annotations

import math
from pathlib import Path
import re
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

from pyopenvba.exceptions import VBARuntimeError
from pyopenvba.interpreter import Interpreter

import engine_fixture as fixture
import engine_funding_export as funding
import engine_market_export as market
import engine_parity as parity
import engine_quote_fixture as quote
from parity_fields import DRAWS_FIELDS, fields_digest

HARNESS = Path(__file__).resolve().parents[1] / 'tools/vba/harness'


def source(name: str) -> str:
    """Use the actual harness in this checkout."""
    return (HARNESS / f'Parity{name}.bas').read_text(encoding='ascii')


def guard(module: str, name: str) -> Interpreter:
    """Exercise the isolated VBA guard and its actual refusal without file or host APIs."""
    body = source(module)
    fields = re.findall(r'^Private Const (?:PARITY_\w+_REFUSED|CODE_LINES) As Long = \d+$', body, re.M)
    for kind, method in (('Sub', 'Refuse'), ('Function', name)):
        block = re.search(rf'^Private {kind} {method}\(.*?^End {kind}$', body, re.M | re.S)
        if block is None:
            raise AssertionError(f'Missing {module}.{method}')
        fields.append(block.group())
    vm = Interpreter()
    vm.add_module('Option Explicit\n' + '\n'.join(fields) + '\n', name=f'Parity{module}')
    return vm


class Offline(unittest.TestCase):
    """Verify each guard's boundary and its use at real transport sites."""

    def test_signed_selector(self) -> None:
        """A signed, already integral engine code passes unchanged, including fault probes."""
        vm = guard('Funding', 'ProbeLong')
        for x in (-2147483648., -1., -0., 1., 2., 4., 2147483647.):
            self.assertEqual(vm.run('ProbeLong', [x]), int(x))
        for x in (-2147483649., -0.5, 0.5, math.nextafter(1., 2.), 2.5, 2147483648., 1e300):
            with self.subTest(x=x), self.assertRaisesRegex(VBARuntimeError, '20707.*selector'):
                vm.run('ProbeLong', [x])
        body = source('Funding')
        self.assertEqual(body.count('ProbeLong(operands('), 5)
        self.assertEqual(body.count('ProbeLong(values('), 2)
        self.assertNotRegex(body, r'CLng\((?:operands|values)\(')
        self.assertLess(body.index('adds > count - 3'), body.index('For k = 4 To 3 + adds'))
        self.assertIn('If code = PARITY_FUNDING_REFUSED Or code = PARITY_FUNDING_NOT_BUILT Then Err.Raise', body)

    def test_seed_and_draw_capacity(self) -> None:
        """The unsigned seed and allocation survive valid boundaries without signed narrowing."""
        seeds = guard('Market', 'WordSeed')
        for token in ('0', '137', '2147483648', '4294967295'):
            self.assertEqual(seeds.run('WordSeed', [token]), float(token))
        for token in ('', '01', '-1', '+1', '1.0', '1e2', '137x', '4294967296', '9' * 11):
            with self.subTest(token=token), self.assertRaisesRegex(VBARuntimeError, '20709.*seed'):
                seeds.run('WordSeed', [token])
        room = guard('Market', 'DrawLineCount')
        largest = (2**31 - 3) // 2129
        for count in (0, 1, 2033, largest):
            self.assertEqual(room.run('DrawLineCount', [count]), 2 + 2129 * count)
        for count in (-1, largest + 1, 2**31 - 1):
            with self.subTest(count=count), self.assertRaisesRegex(VBARuntimeError, '20709.*codes'):
                room.run('DrawLineCount', [count])
        body = source('Market')
        self.assertIn('EngineRandom_SeedState WordSeed(tokens(0))', body)
        self.assertIn('ReDim mLines(1 To DrawLineCount(codeCount))', body)
        self.assertLess(body.index('years > 125'), body.index('words = 6 * years'))

    def test_sizes_before_arithmetic(self) -> None:
        """Catch sites where Calc can silently promote an expression Excel evaluates as Long."""
        f, m, q = source('Funding'), source('Market'), source('Quote')
        self.assertEqual(f.count('UBound(tokens) - 1 <> 4 * CDbl(count)'), 2)
        self.assertIn('UBound(tokens) - 1 <> 4 * CDbl(count)', m)
        self.assertIn('UBound(tokens) - 1 <> CDbl(width) * count', m)
        self.assertEqual((f + m).count('total - 1 <> expected'), 3)
        self.assertIn('total - 1 <> 2 * CDbl(expected)', m)
        for leg in ('mPairLeg', 'leg'):
            self.assertIn(f'CDbl({leg} - 1) * PATH_FLEXIBLE', m)
        self.assertLess(q.index('count > total - at - 1'), q.index('ReDim values(1 To count)'))
        self.assertLess(q.index('requests > total - at'), q.index('For k = 1 To requests'))
        self.assertLess(q.index('If requests = total - at Then Exit Do'), q.index('at = at + requests + 1'))
        self.assertNotIn('If at + requests', q)
        self.assertNotIn('If at + count', q)


class InCalc(unittest.TestCase):
    """Collect fresh, unmodified loader responses in an isolated profile."""

    profile: Path

    @classmethod
    def setUpClass(cls) -> None:
        """Honor mandatory Calc and allow an explicit skip only on optional discovery."""
        scratch = TemporaryDirectory(prefix='transport-profile-')
        cls.addClassCleanup(scratch.cleanup)
        cls.profile = Path(scratch.name).resolve() / 'profile'
        status, reason = parity.settle(parity.create_profile(cls.profile), required=parity.calc_required())
        if status == 'skip':
            raise unittest.SkipTest(reason)
        if status != 'run':
            raise AssertionError(reason)
        parity.install_profile(cls.profile, parity.loader_sources())

    def setUp(self) -> None:
        """Reuse the test's own fixture folder to expose stale results on refusal."""
        scratch = TemporaryDirectory(prefix='transport-input-')
        self.addCleanup(scratch.cleanup)
        self.folder = Path(scratch.name).resolve()

    def invoke(self, name: str, *, refusal: str = '', answered: int = 1) -> None:
        """Require the named protocol refusal or the exact positive count and ledger."""
        folder = self.folder
        outcome = parity.run_macro(self.profile, f'Standard.Parity{name}.Parity{name}_Run',
                                   {parity.FOLDER_VARIABLE: str(folder)}, limit=60,
                                   started=folder / 'started.txt', done=folder / 'done.txt')
        self.assertEqual(outcome.status, 'failed' if refusal else 'done', outcome.detail)
        self.assertEqual((folder / 'started.txt').read_text().strip(), 'started')
        self.assertEqual((folder / 'done.txt').read_text().strip(), outcome.status)
        if refusal:
            code = {'Quote': 20706, 'Funding': 20707, 'Market': 20709}[name]
            line = (folder / 'error.txt').read_text()
            self.assertTrue(line.startswith(f'Error {code}:'), line)
            self.assertIn(refusal, line)
            for item in ('answered', 'actual', 'receipt', 'words', 'refused', 'again', 'purity'):
                self.assertFalse((folder / f'{item}.txt').exists(), item)
        else:
            self.assertEqual((folder / 'answered.txt').read_text().strip(), str(answered))
            if (folder / 'expected.txt').exists():
                expected = (folder / 'expected.txt').read_text().splitlines()
                self.assertTrue(expected)
                self.assertCountEqual((folder / 'actual.txt').read_text().splitlines(), expected)

    def test_funding_selectors(self) -> None:
        """Pair malformed flags with deliberate domain faults that must stay on the ledger."""
        def positive() -> None:
            """Real constant, rooted and legal probes retain the Python results by exact tokens."""
            probes = [funding.Probe('index', 'walkconstant', (2.,), (8.,)),
                      funding.Probe('status', 'statusclass', (-1.,), (), funding.SCHEDULE_FAULT),
                      funding.Probe('zero', 'walkconstant', (0.,), (), funding.WALK_FAULT),
                      funding.Probe('missing', 'walkconstant', (4.,), (), funding.WALK_FAULT),
                      funding.root_probe('root', -1., 1., 0., 0.),
                      funding.legal_probe('queries', 0., 12., (), (('next', 0.),))]
            funding.write_probes(self.folder, probes)
            self.invoke('Funding', answered=len(probes))

        positive()
        for op, values, reason in (
            ('walkconstant', (2.5,), 'selector'), ('walkconstant', (2147483648.,), 'selector'),
            ('statusclass', (-2147483649.,), 'selector'), ('firstroot', (-1., 1., 0., 0., .5), 'selector'),
            ('legal', (0., 12., .5), 'selector'), ('legal', (0., 12., 0., math.nextafter(1., 2.), 0.), 'selector'),
            ('legal', (0., 12., 2147483647.), 'addition'), ('legal', (0., 12., -1.), 'addition'),
            ('legal', (0., 12., 0., 1.), 'query'), ('statusclass', (), 'operand'),
        ):
            with self.subTest(op=op, values=values):
                funding.write_probes(self.folder, [funding.Probe('bad', op, values, ())])
                self.invoke('Funding', refusal=reason)
        walk = next(w for w in funding.constructed_walks() if any(k == 2 for k, _ in w.table))
        funding.write_walks(self.folder, 'table', [walk])
        self.invoke('Funding')
        self.assertEqual((self.folder / 'receipt.txt').read_text(), (self.folder / 'receipt_expected.txt').read_text())
        path = self.folder / 'walks.txt'
        lines = path.read_text().splitlines(True)
        i = next(j for j, line in enumerate(lines) if line.startswith('status '))
        for side, status, reason in ((.5, 11., 'selector'), (0., 10.5, 'selector'), (2., 11., 'side')):
            with self.subTest(side=side, status=status):
                lines[i] = funding._line('status', (side, 11., status))
                path.write_text(''.join(lines))
                self.invoke('Funding', refusal=reason)
        lines[1] = 'constants 536870912\n'
        path.write_text(''.join(lines))
        self.invoke('Funding', refusal="line's numbers")
        positive()

    def test_query_validation_precedes_engine_faults(self) -> None:
        """An invalid selector must not be hidden by reset or an earlier query's domain fault."""
        reset = funding.legal_probe('reset', -1., 10., (), ())
        lookup = funding.legal_probe('lookup', 0., 10., (2.,), (('next', funding.LARGE),))
        controls = [reset, lookup]
        self.assertEqual([p.status for p in controls], [funding.LEGAL_FAULT] * 2)
        funding.write_probes(self.folder, controls)
        self.invoke('Funding', answered=2)
        original = (self.folder / 'actual.txt').read_bytes()
        for prior, kind, reason in ((reset, 2.5, 'selector'), (lookup, 2147483648., 'selector'),
                                    (lookup, 6., 'legal-set query')):
            with self.subTest(prior=prior.check, kind=kind):
                bad = funding.Probe('bad', 'legal', (*prior.operands, kind, 0.), ())
                funding.write_probes(self.folder, [reset, bad])
                self.invoke('Funding', refusal=reason)
        funding.write_probes(self.folder, controls)
        self.invoke('Funding', answered=2)
        self.assertEqual((self.folder / 'actual.txt').read_bytes(), original)

    def test_probe_and_setting_sizes(self) -> None:
        """No short input can force a Long product, allocation or fictitious success."""
        for name in ('Funding', 'Market'):
            with self.subTest(module=name):
                if name == 'Funding':
                    funding.write_probes(self.folder, [funding.Probe('constant', 'walkconstant', (2.,), (8.,))])
                else:
                    market.write_exact_probes(self.folder, [market.ExactProbe('sum', 'fsum', (1.,), (1.,))])
                self.invoke(name)
                path = self.folder / 'probes.txt'
                path.write_text('count 1\n1 536870912\n')
                self.invoke(name, refusal="probe's operands")
                path.write_text('count 2147483647\n')
                manifest = self.folder / 'manifest.txt'
                manifest.write_text(manifest.read_text().replace('count_probes 1', 'count_probes 2147483647'))
                self.invoke(name, refusal='manifest counts')
        for count, text, reason in ((1073741824, '', 'manifest counts'),
                                    (1, 'setting 536870912\ncodes 0\n', "setting line's numbers"),
                                    (1, 'setting 0\ncodes 2147483647\n', "codes line's numbers")):
            with self.subTest(count=count, text=text):
                fixture.write_manifest(self.folder, fixture.Manifest(
                    'draws', fields_digest(DRAWS_FIELDS), {'settings': count}))
                (self.folder / 'settings.txt').write_text(f'count {count}\n{text}')
                self.invoke('Market', refusal=reason)

    def test_word_limits(self) -> None:
        """Preserve every word through 125 years and all 32 bits of a decimal seed."""
        trials = [(0, 1, 0), (137, 1, 1), (4294967295, 1000, 125)]
        expected = {(seed, trial): ''.join(f'{w:08x}' for w in market.stream_words(seed, trial, years))
                    for seed, trial, years in trials}
        for retry in (False, True):
            market.write_word_trials(self.folder, trials)
            self.invoke('Market', answered=len(trials))
            self.assertEqual(market.read_words(self.folder / 'words.txt'), expected)
            if not retry:
                for trial in ('137 1 -1', '137 1 126', '137 1 357913942', '137x 1 1', '4294967296 1 1'):
                    with self.subTest(trial=trial):
                        market.write_word_trials(self.folder, [(137, 1, 1)])
                        (self.folder / 'trials.txt').write_text(f'count 1\n{trial}\n')
                        self.invoke('Market', refusal='years' if trial.startswith('137 ') else 'seed')
                path = self.folder / 'manifest.txt'
                path.write_text(path.read_text().replace('count_trials 1', 'count_trials 2147483647'))
                (self.folder / 'trials.txt').write_text('count 2147483647\n')
                self.invoke('Market', refusal='manifest counts')

    def test_quote_remaining_rows(self) -> None:
        """Alter counts before and after a real facts vector without touching the engine."""
        with patch('precision_moves.names', return_value=('tx-single',)):
            case = quote.capture(('households',))[0]
        case.requests = [(quote.OP_PLAIN, False, 0, 0.)]
        quote.write_fixture(self.folder, [case])
        self.invoke('Quote')
        path = self.folder / 'cases.txt'
        original = path.read_text()
        lines = original.splitlines()
        lines[1] += ' 0'
        for text, reason in [('case 1 2147483647\n', 'case ends early'),
                             ('\n'.join(lines) + '\n', 'Not one case value'),
                             (original.replace('requests 1', 'requests 2147483647'), 'requests end early'),
                             (original.replace('requests 1', 'requests -1'), 'requests end early')]:
            with self.subTest(reason=reason):
                path.write_text(text)
                self.invoke('Quote', refusal=reason)
        path.write_text(original)
        self.invoke('Quote')
