"""Check procedure, parameter and Dim names, and procedure headers, without interpreting the module's code."""

from collections.abc import Callable, Mapping
from itertools import groupby
import re
import warnings

from pyopenvba.exceptions import VBACompileError
from pyopenvba.interpreter import tokenize
from pyopenvba.interpreter._preprocess import strip_directives

from vba_lint import PROCEDURE_LINE, _lines


# MS-VBAL 3.3.5.2 defines the words excluded from an ordinary IDENTIFIER.
# https://learn.microsoft.com/en-us/openspecs/microsoft_general_purpose_programming_languages/ms-vbal/7df907cb-ab6c-40d3-aa81-272742ce00c3
RESERVED = frozenset("""
    abs addressof and any array as attribute boolean byref byte byval call case cbool cbyte ccur
    cdate cdbl cdec cdecl cint circle clng clnglng clngptr close const csng cstr currency cvar cverr
    date debug decimal declare defbool defbyte defcur defdate defdbl defdec defint deflng deflnglng
    deflngptr defobj defsng defstr defvar dim do doevents double each else elseif empty end endif
    enum eqv erase event exit false fix for friend function get global gosub goto if imp implements
    in input inputb int integer is lbound len lenb let like lineinput lock long longlong longptr loop
    lset me mod new next not nothing null on open option optional or paramarray preserve print private
    pset public put raiseevent redim rem resume return rset scale seek select set sgn shared single
    spc static stop string sub tab then to true type typeof ubound unlock until variant vb_base
    vb_control vb_creatable vb_customizable vb_description vb_exposed vb_ext_key vb_globalnamespace
    vb_helpid vb_invoke_func vb_invoke_property vb_invoke_propertyput vb_invoke_propertyputref
    vb_memberflags vb_name vb_predeclaredid vb_procdata vb_templatederived vb_usermemid
    vb_vardescription vb_varhelpid vb_varmemberflags vb_varprocdata vb_varusermemid wend while
    with withevents write xor
""".split())
DIRECTIVE = re.compile(r'^\s*#\s*(if\b|end\s*if\b)', re.IGNORECASE)


def desktop_vba(text: str, *, ordered: bool = False, shared: bool = False,
                retirement: bool = False) -> tuple[str, ...]:
    """Normalize only casing Excel rewrites in reviewed members and built-ins."""
    split = re.compile(r'("(?:[^"\n]|"")*")')
    members = 'count|hasformula|column|name|areas'
    if ordered:
        members += '|rows|address'
    if retirement:
        members += '|offset'
    builtins = 'left|right' if shared else 'left'
    cases = re.compile(rf'\.(?:{members})\b|\b(?:{builtins})(?=\$\()', re.IGNORECASE)
    return tuple(''.join(token if i % 2 else cases.sub(lambda match: match[0].lower(), token)
                         for i, token in enumerate(split.split(line))) for line in text.splitlines())


def unconditional_source(source):
    """Retain unconditional declarations if a custom directive expression exceeds the preprocessor."""
    depth = 0
    lines = []
    for line in source.splitlines():
        directive = DIRECTIVE.match(line)
        if directive:
            depth += 1 if directive[1].lower() == 'if' else -1
            if depth < 0:
                raise ValueError('Unmatched #End If in VBA conditional declarations.')
        lines.append('' if directive or depth else line)
    if depth:
        raise ValueError('Unclosed #If in VBA conditional declarations.')
    return '\n'.join(lines)


def declaration_sources(source):
    if not any(DIRECTIVE.match(line) for line in source.splitlines()):
        return (source,)
    # VBA7 Mac, 32-bit Windows and 64-bit Windows each compile one side of platform directives.
    profiles = ({'Mac': True, 'MacOffice16': True, 'Win32': False, 'Win64': False},
                {'Win64': False}, {'Win64': True})
    try:
        return tuple(dict.fromkeys(strip_directives(source, constants=profile) for profile in profiles))
    except VBACompileError as error:
        # The pinned preprocessor supports fewer constant expressions than Excel.
        plain_source = unconditional_source(source)
        warnings.warn(f'Conditional VBA declarations require Excel verification ({error}).', stacklevel=2)
        return (plain_source,)


def check_names(tokens, *, parameters: bool = False) -> None:
    """Reject bare keywords where VBA expects an identifier, including parameter lists."""
    modifiers = ('optional', 'byref', 'byval', 'paramarray') if parameters else ('withevents',)
    kind = 'parameter' if parameters else 'variable'
    # The first token and those following top-level commas are declaration names.
    depth = 0
    want_name = True
    for token in tokens:
        if want_name:
            if token.kind == 'ident' and token.lower in modifiers:
                continue
            name = token.lower.rstrip('%&^!#@$')
            if token.kind == 'ident' and name in RESERVED:
                raise ValueError(f'Line {token.line}: reserved VBA {kind} name {token.text!r}.')
            want_name = False
        if token.kind == 'op':
            if token.text == '(':
                depth += 1
            elif token.text == ')':
                depth -= 1
            elif token.text == ',' and depth == 0:
                want_name = True


def audit_vba_declarations(source):
    """Catch duplicate procedures and reserved parameter and Dim names in each selected compilation branch."""
    for active in declaration_sources(source):
        procedures = {}
        member_block = None
        tokens = tokenize(active, retain_errors=True)
        for boundary, group in groupby(tokens, lambda token: token.kind in ('eos', 'eof')):
            if boundary:
                continue
            statement = list(group)
            words = [token.lower if token.kind == 'ident' else '' for token in statement]
            if member_block:
                if words == ['end', member_block]:
                    member_block = None
                continue
            index = 0
            while index < len(words) and words[index] in ('public', 'private', 'friend', 'static', 'declare', 'ptrsafe'):
                index += 1
            if index == len(words):
                continue
            declaration = words[index]
            if declaration in ('type', 'enum'):
                member_block = declaration
                continue
            if declaration == 'dim':
                first = index + 1
                if words[first:first + 1] == ['shared']:
                    first += 1
                check_names(statement[first:])
                continue
            if declaration in ('sub', 'function'):
                kind = 'procedure'
                index += 1
            elif declaration == 'property' and index + 1 < len(words) and words[index + 1] in ('get', 'let', 'set'):
                kind = words[index + 1]
                index += 2
            else:
                continue
            if index >= len(statement) or statement[index].kind not in ('ident', 'bracket'):
                continue
            token = statement[index]
            name = token.lower.rstrip('%&^!#@$') if token.kind == 'ident' else token.lower
            previous = procedures.setdefault(name, {})
            if previous and (kind in previous or kind == 'procedure' or 'procedure' in previous):
                first = min(previous.values())
                raise ValueError(f'Line {token.line}: duplicate VBA procedure {name!r} (first at line {first}).')
            previous[kind] = token.line
            # External declarations can include Lib and Alias strings before the list.
            for start in range(index + 1, len(statement)):
                if statement[start].text == '(':
                    check_names(statement[start + 1:], parameters=True)
                    break


# A `Python:` value in the form `module:qualname`.
QUALNAME = re.compile(r'[A-Za-z_][\w.]*:[A-Za-z_][\w.]*')
HEADER_FIELDS = ('Rule', 'Source', 'Python')


def procedure_headers(source: str) -> list[tuple[str, list[str]]]:
    """Return each procedure of one module with the text of the comment lines directly above it, top first.

    A comment line is one the lint reads as a comment with no code: an apostrophe or `Rem`
    line, with or without text. The walk stops at the first line with code or no comment.
    """
    lines = _lines(source)
    headers: list[tuple[str, list[str]]] = []
    for index, line in enumerate(lines):
        match = PROCEDURE_LINE.match(line.code)
        if not match:
            continue
        header: list[str] = []
        above = index - 1
        while above >= 0 and lines[above].comment is not None and not lines[above].code.strip():
            header.insert(0, (lines[above].comment or '').strip())
            above -= 1
        # The pattern ends on the first letter of the name.
        name = re.split(r'\W', line.code[match.end() - 1:], maxsplit=1)[0]
        headers.append((name, header))
    return headers


def header_fields(header: list[str]) -> dict[str, list[str]]:
    """Return the values of the `Rule:`, `Source:` and `Python:` lines of one header."""
    return {field: [text.partition(':')[2].strip() for text in header if text.startswith(f'{field}:')]
            for field in HEADER_FIELDS}


def hides_next_line(comment: str) -> bool:
    """Say whether VBA reads the line after this comment as more comment, by the lint's own line reader."""
    return _lines(f"'{comment}\nx")[1].comment is not None


def header_findings(modules: Mapping[str, str], steps: Mapping[str, str],
                    resolves: Callable[[str], bool]) -> dict[str, list[str]]:
    """Return what breaks port rule 21 in each procedure, named `Module.Procedure`.

    `modules` holds each module's text, `steps` the step register, and `resolves` says whether
    one source exists. A comment that hides its next line can hide a whole procedure, so it is
    named by its module. No build calls this: a missing comment must not stop one.
    """
    findings: dict[str, list[str]] = {}
    found: set[str] = set()
    for module, source in modules.items():
        hidden = [line.number for line in _lines(source) if line.comment and hides_next_line(line.comment)]
        if hidden:
            findings[module] = [f'The comment of line {number} ends in " _" and hides the next line.' for number in hidden]
        for procedure, header in procedure_headers(source):
            name = f'{module}.{procedure}'
            found.add(name)
            fields = header_fields(header)
            # The comment of a procedure starts with what it does. One with no comment lacks its fields too.
            said = ['Its first line does not say what it does.'] if header and (
                not header[0] or header[0].partition(':')[0] in HEADER_FIELDS) else []
            said += [f'It needs one `{field}:` line with text.' for field in ('Rule', 'Source')
                    if len(fields[field]) != 1 or not fields[field][0]]
            said += [f'The source {item.strip()!r} does not resolve.' for value in fields['Source']
                     for item in value.split(',') if not resolves(item.strip())]
            if fields['Python'] != ([steps[name]] if name in steps else []):
                said.append(f'Its `Python:` lines are {fields["Python"]}, and the step register has {steps.get(name)!r}.')
            if said:
                findings.setdefault(name, []).extend(said)
    for name in steps:
        if name not in found:
            findings[name] = ['The step register names a procedure that does not exist.']
    return findings
