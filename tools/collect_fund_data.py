"""Collect the listed funds' SEC filings, for the yearly refresh of ``tools/fund_data``.

A person runs this. It asks for the contact email the SEC wants automated programs to give, sends it only to
www.sec.gov, and does not save it. A run that stops can be started again and carries on where it was.

    python tools/collect_fund_data.py FOLDER 2025q4 2026q1 2026q2 2026q3 2026-10 2026-11

FOLDER is outside the repository or in its ignored ``private`` folder. The other arguments name the SEC's prospectus
data sets of the last twelve months, because every fund renews its prospectus once a year. ``--funds VXF VGIT`` after
them collects those funds alone, into a folder of their own: use it for a fund that is to join the list. The run saves:

- ``returns-by-filing.csv``: three monthly returns from each Form N-PORT filing;
- ``prospectus-*.csv``: the rows about these funds from the data sets, for fees and past returns;
- ``annual-reports/`` and ``annual-reports.csv``: the newest annual report of each fund;
- ``problems.txt``: everything that could not be read.

A person then reads ``facts.csv`` out of the reports, and a second reader checks it. ``prospectus-returns.csv`` holds the
yearly, best, worst and part-year returns of the ``num`` tables. The end of a part year is stated only in the ``txt``
tables: the date beside it in ``num`` is another one.
"""

from __future__ import annotations

import argparse
import csv
import gzip
import http.client
import io
import json
import re
import ssl
import sys
import tempfile
import threading
import time
import urllib.error
import urllib.request
import zipfile
from collections.abc import Iterable, Iterator, Sequence
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from typing import IO

from fund_risk import FUNDS, SOURCE

# The ticker a fund had when the SEC's table was made.
FORMER = {'SPYM': 'SPLG'}
GAP = 0.2  # Seconds between requests: five a second, half of the SEC's limit.
FIELDS = ('ticker', 'series', 'class', 'period', 'filed', 'form', 'rtn1', 'rtn2', 'rtn3', 'url')
SITE = 'https://www.sec.gov/'
FEED = SITE + 'cgi-bin/browse-edgar?action=getcompany&owner=include&output=atom'
SETS = SITE + 'files/dera/data/mutual-fund-prospectus-risk/return-summary-data-sets/'
INDEX_NAMES = re.compile(r'index|member|bloomberg|ftse|msci|crsp|s&p|dow|russell|ice ', re.I)
MAC_CERTIFICATES = Path('/etc/ssl/cert.pem')
REFUSED = (403, 429)
LONG_TEXT = 1500  # Characters kept of a text in a prospectus table.
BATCH = 50  # Filings read between two saves.
Ids = dict[str, tuple[str, str]]
Rows = list[dict[str, str]]


class _SameSite(urllib.request.HTTPRedirectHandler):
    """Follows a redirect only within the SEC's site, because the contact address goes with every request."""

    def redirect_request(self, req: urllib.request.Request, fp: IO[bytes], code: int, msg: str,
                         headers: http.client.HTTPMessage, newurl: str) -> urllib.request.Request | None:
        """Refuse any other address."""
        if not newurl.startswith(SITE):
            raise OSError(f'The SEC sent the request on to another site: {newurl}')
        return super().redirect_request(req, fp, code, msg, headers, newurl)


class Sec:
    """Reads www.sec.gov, and no other site, at the pace it allows."""

    def __init__(self, contact: str) -> None:
        """Keep the contact address in memory for this run only."""
        self._agent = f'fund-returns-research {contact}'
        self._lock, self._next = threading.Lock(), 0.0
        trust = ssl.create_default_context()
        if not trust.get_ca_certs() and MAC_CERTIFICATES.exists():
            trust.load_verify_locations(MAC_CERTIFICATES)
        self._opener = urllib.request.build_opener(_SameSite, urllib.request.HTTPSHandler(context=trust))

    def open(self, url: str) -> http.client.HTTPResponse:
        """Open one page after waiting for its turn."""
        if not url.startswith(SITE):
            raise ValueError(f'Not an SEC address: {url}')
        with self._lock:
            wait = self._next - time.monotonic()
            self._next = max(self._next, time.monotonic()) + GAP
        time.sleep(max(0.0, wait))
        request = urllib.request.Request(url, headers={'User-Agent': self._agent})
        page: http.client.HTTPResponse = self._opener.open(request, timeout=120)
        return page

    def text(self, url: str, stop: bytes | None = None) -> str:
        """Return a page, or only the part up to ``stop``."""
        data = b''
        for part in self._parts(url, 1 << 16):
            data += part
            if stop is not None and stop in data:
                break
        return data.decode('utf-8', 'replace')

    def save(self, url: str, out: IO[bytes]) -> None:
        """Copy one large file to disk."""
        for part in self._parts(url, 1 << 20):
            out.write(part)

    def _parts(self, url: str, size: int) -> Iterator[bytes]:
        """Read a page in parts. A page that ends too early is an error, never a short file."""
        try:
            with self.open(url) as page:
                while part := page.read(size):
                    yield part
                if page.length:
                    raise OSError(f'{url} was cut short.')
        except http.client.HTTPException as error:
            raise OSError(f'{url} was cut short: {error}') from error


def chosen(named: Sequence[str] | None) -> tuple[str, ...]:
    """Return the funds of a run: the listed ones, or the tickers a person named."""
    if named is None:
        return FUNDS
    if len(set(named)) != len(named) or not all(re.fullmatch(r'[A-Z]{1,5}', ticker) for ticker in named):
        raise ValueError('Name each fund once by its ticker, in capital letters.')
    return tuple(named)


def match(table: dict[str, list[list[str]]], funds: Sequence[str] = FUNDS) -> Ids:
    """Return the series and class ids of each fund in the SEC's fund table."""
    column = {str(name): place for place, name in enumerate(table['fields'])}
    known = {row[column['symbol']]: (row[column['seriesId']], row[column['classId']]) for row in table['data']}
    names = {fund: fund if fund in known else FORMER.get(fund, fund) for fund in funds}
    return {fund: known[name] for fund, name in names.items() if name in known}


def listed(feed: str, form: str) -> list[tuple[str, str, str]]:
    """Return the filing date, form and folder of each filing in an SEC feed whose form starts with ``form``."""
    found = []
    for entry in re.findall(r'<entry>.*?</entry>', feed, re.S):
        link, kind, date = (re.search(fr'<{tag}>\s*(.*?)\s*</{tag}>', entry, re.S)
                            for tag in ('filing-href', 'filing-type', 'filing-date'))
        if link and kind and date and kind[1].startswith(form):
            found.append((date[1], kind[1], link[1].replace('http://', 'https://').rsplit('/', 1)[0]))
    return found


def returns(document: str, wanted: str) -> tuple[str, str, str, str]:
    """Return the period end and the three monthly returns that a filing gives for one share class."""
    period = re.search(r'<(?:\w+:)?repPdDate>\s*(.*?)\s*<', document)
    if not period:
        raise ValueError('no period date')
    for tag in re.findall(r'<(?:\w+:)?monthlyTotReturn\s[^>]*>', document):
        values = dict(re.findall(r'(\w+)\s*=\s*"([^"]*)"', tag))
        if values.get('classId') == wanted:
            return period[1], values.get('rtn1', ''), values.get('rtn2', ''), values.get('rtn3', '')
    raise ValueError(f'no returns for class {wanted}')


def table(archive: zipfile.ZipFile, name: str) -> Iterable[dict[str, str]]:
    """Open one tab-separated table of a data set. A set without it gives no rows."""
    found = [item for item in archive.namelist() if item.rsplit('/', 1)[-1].lower() == f'{name}.tsv']
    if not found:
        return []
    return csv.DictReader(io.TextIOWrapper(archive.open(found[0]), 'utf-8', newline='\n'), delimiter='\t', quoting=csv.QUOTE_NONE)


def select(archive: zipfile.ZipFile, series: set[str]) -> dict[str, Rows]:
    """Return the rows of a data set that belong to the given series, and the names of their indexes."""
    kept = {name: [row for row in table(archive, name) if row.get('series') in series] for name in ('num', 'txt')}
    filings = {row['adsh'] for rows in kept.values() for row in rows}
    kept['sub'] = [row for row in table(archive, 'sub') if row['adsh'] in filings]
    kept['scn'] = [row for row in table(archive, 'scn') if row.get('seriesid') in series]
    kept['lab'] = [row for row in table(archive, 'lab')
                   if row['adsh'] in filings and INDEX_NAMES.search(row['tag'] + ' ' + (row.get('std') or ''))]
    for row in kept['txt']:
        for field, value in row.items():
            if isinstance(value, str) and len(value) > LONG_TEXT:
                row[field] = value[:LONG_TEXT] + ' [cut]'
    return kept


def pages(listing: str) -> list[str]:
    """Return a report's own pages from a filing's file list, without the SEC's generated ones."""
    names = [item['name'] for item in json.loads(listing)['directory']['item']]
    return [name for name in names if re.fullmatch(r'[\w.-]+\.html?', name) and not re.match(r'R\d+\.', name) and 'index' not in name]


def save(path: Path, rows: Rows) -> None:
    """Write one table whole, then put it in place."""
    part = path.with_suffix('.part')
    with part.open('w', encoding='utf-8', newline='') as out:
        writer = csv.DictWriter(out, list(dict.fromkeys(field for row in rows for field in row if field)), extrasaction='ignore')
        writer.writeheader()
        writer.writerows(rows)
    part.replace(path)


def collect_returns(sec: Sec, ids: Ids, folder: Path, problems: list[str]) -> None:
    """Add the filings that are not in ``returns-by-filing.csv`` yet."""
    path = folder / SOURCE
    rows: Rows = []
    if path.exists():
        with path.open(encoding='utf-8', newline='') as old:
            rows = list(csv.DictReader(old))
    done = {(row['ticker'], row['url']) for row in rows}
    jobs = []
    for ticker, (series, share) in ids.items():
        filings: list[tuple[str, str, str]] = []
        for start in range(0, 1000, 100):
            feed = sec.text(f'{FEED}&type=NPORT-P&count=100&CIK={series}&start={start}')
            filings += listed(feed, 'NPORT-P')
            if feed.count('<entry>') < 100:
                break
        print(f'{ticker}: {len(filings)} monthly-return filings', flush=True)
        jobs += [(ticker, series, share, filed, form, f'{place}/primary_doc.xml') for filed, form, place in sorted(set(filings))]

    def read(job: tuple[str, ...]) -> dict[str, str] | None:
        """Read one filing up to its list of holdings."""
        ticker, series, share, filed, form, url = job
        try:
            period, *values = returns(sec.text(url, b'invstOrSecs>'), share)
        except urllib.error.HTTPError as error:
            if error.code in REFUSED:
                raise
            problems.append(f'{ticker} {url}: HTTP {error.code}')
            return None
        except (ValueError, OSError) as error:
            problems.append(f'{ticker} {url}: {error}')
            return None
        return dict(zip(FIELDS, (ticker, series, share, period, filed, form, *values, url), strict=True))

    try:
        with ThreadPoolExecutor(4) as pool:
            for row in pool.map(read, [job for job in jobs if (job[0], job[-1]) not in done]):
                if row:
                    rows.append(row)
                    if len(rows) % BATCH == 0:
                        save(path, rows)
    finally:
        if rows:
            save(path, rows)


def collect_prospectuses(sec: Sec, ids: Ids, sets: list[str], folder: Path, problems: list[str]) -> None:
    """Read each data set once and keep only the rows about these funds."""
    for period in sets:
        if (folder / f'prospectus-{period}-num.csv').exists():
            print(f'{period}: already saved')
            continue
        print(f'{period}: downloading (10 to 55 MB)', flush=True)
        with tempfile.TemporaryFile() as held:
            try:
                sec.save(f'{SETS}{period}_rr1.zip', held)
                with zipfile.ZipFile(held) as archive:
                    kept = select(archive, {series for series, _ in ids.values()})
            except urllib.error.HTTPError as error:
                if error.code in REFUSED:
                    raise
                problems.append(f'{period}: HTTP {error.code}')
                continue
            except zipfile.BadZipFile:
                problems.append(f'{period}: not a complete zip file')
                continue
        for name in ('txt', 'sub', 'scn', 'lab', 'num'):  # num is last: it marks the set as saved.
            save(folder / f'prospectus-{period}-{name}.csv', kept[name])


def collect_reports(sec: Sec, ids: Ids, folder: Path, problems: list[str]) -> None:
    """Save the newest annual report of each fund. Funds that share one report share its files."""
    held = folder / 'annual-reports'
    held.mkdir(exist_ok=True)
    rows: Rows = []
    for ticker, (series, share) in ids.items():
        try:
            found = [item for item in listed(sec.text(f'{FEED}&type=N-CSR&count=40&CIK={series}'), 'N-CSR') if item[1] == 'N-CSR']
            if not found:
                problems.append(f'{ticker}: no annual report listed')
                continue
            filed, _, place = max(found)
            names = pages(sec.text(f'{place}/index.json'))
            if not names:
                problems.append(f'{ticker}: no pages in {place}')
                continue
            for name in names:
                target = held / f'{place.rsplit("/", 1)[1]}-{name}.gz'
                if not target.exists():
                    part = target.with_suffix('.part')
                    with gzip.open(part, 'wb') as out:
                        sec.save(f'{place}/{name}', out)
                    part.replace(target)
                rows.append({'ticker': ticker, 'series': series, 'share': share, 'filed': filed, 'url': f'{place}/{name}', 'file': target.name})
            print(f'{ticker}: annual report filed {filed}', flush=True)
        except urllib.error.HTTPError as error:
            if error.code in REFUSED:
                raise
            problems.append(f'{ticker}: HTTP {error.code}')
        except (OSError, ValueError, KeyError) as error:
            problems.append(f'{ticker}: {error}')
    save(folder / 'annual-reports.csv', rows)


def main() -> int:
    """Collect all three sets and name everything that is missing."""
    parser = argparse.ArgumentParser(description='Collect the listed funds\' SEC filings for the yearly refresh.')
    parser.add_argument('folder', type=Path, help='where to save the files, outside the repository')
    parser.add_argument('sets', nargs='+', help='prospectus data sets, such as 2026q1 or 2026-10')
    parser.add_argument('--funds', nargs='+', metavar='TICKER', help='collect these funds alone, in a folder of their own')
    options = parser.parse_args()
    try:
        funds = chosen(options.funds)
    except ValueError as error:
        print(f'{error} Nothing was sent.')
        return 1
    contact = input('Contact email to give the SEC: ').strip()
    if not re.fullmatch(r'[^@\s]+@[^@\s]+\.[^@\s]+', contact):
        print('That is not an email address. Nothing was sent.')
        return 1
    csv.field_size_limit(10 ** 9)
    options.folder.mkdir(parents=True, exist_ok=True)
    problems: list[str] = []
    sec = Sec(contact)
    try:
        ids = match(json.loads(sec.text(SITE + 'files/company_tickers_mf.json')), funds)
        problems += [f'{fund}: not in the SEC table' for fund in funds if fund not in ids]
        collect_returns(sec, ids, options.folder, problems)
        collect_prospectuses(sec, ids, options.sets, options.folder, problems)
        collect_reports(sec, ids, options.folder, problems)
    except urllib.error.HTTPError as error:
        print(f'The SEC refused a request ({error.code}). Wait ten minutes and run this again; it carries on where it was.')
        return 1
    except OSError as error:
        print(f'Could not reach the SEC: {error}. Run this again; it carries on where it was.')
        return 1
    (options.folder / 'problems.txt').write_text(''.join(f'{line}\n' for line in problems), encoding='utf-8')
    print(f'Finished. {len(ids)} funds, {len(problems)} problems' + (' (see problems.txt).' if problems else '.'))
    return 1 if problems else 0


if __name__ == '__main__':
    sys.exit(main())
