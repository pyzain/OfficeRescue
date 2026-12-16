#!/usr/bin/env python3
"""Writes docs/WHAT-IT-CHECKS.md from the check classes in src/.

    python3 tools/make_check_list.py

The list is read from the source, so it cannot drift from what the tool really does.
"""
import os
import re
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
FILES = ['40-checks-system.ps1', '41-checks-network.ps1', '42-checks-logs.ps1']


def split_args(text):
    """Splits a PowerShell argument list at top-level commas (quotes and brackets respected)."""
    out, cur, depth, i, quote = [], [], 0, 0, None
    while i < len(text):
        ch = text[i]
        if quote:
            cur.append(ch)
            if ch == quote:
                if i + 1 < len(text) and text[i + 1] == quote:
                    cur.append(text[i + 1])
                    i += 1
                else:
                    quote = None
        elif ch in ('"', "'"):
            quote = ch
            cur.append(ch)
        elif ch in '([{':
            depth += 1
            cur.append(ch)
        elif ch in ')]}':
            depth -= 1
            cur.append(ch)
        elif ch == ',' and depth == 0:
            out.append(''.join(cur).strip())
            cur = []
        else:
            cur.append(ch)
        i += 1
    if cur:
        out.append(''.join(cur).strip())
    return out


def literal_text(expr):
    """Readable text of a string expression: literals kept, variables shown as an ellipsis."""
    expr = expr.strip()
    if expr.startswith('(') and expr.endswith(')'):
        expr = expr[1:-1]
    parts = re.findall(r"'((?:[^']|'')*)'|(\$[A-Za-z_][\w.\[\]]*)", expr)
    text = ''
    for lit, var in parts:
        if lit != '' or not var:
            text += lit.replace("''", "'")
        else:
            text += '...'
    text = re.sub(r'(\.\.\.)+', '...', text)
    return text.strip()


def find_calls(body):
    calls = []
    for m in re.finditer(r"\$this\.Note\(", body):
        start = m.end()
        depth, i, quote = 1, start, None
        while i < len(body) and depth > 0:
            ch = body[i]
            if quote:
                if ch == quote:
                    if i + 1 < len(body) and body[i + 1] == quote:
                        i += 1
                    else:
                        quote = None
            elif ch in ('"', "'"):
                quote = ch
            elif ch == '(':
                depth += 1
            elif ch == ')':
                depth -= 1
            i += 1
        calls.append(body[start:i - 1])
    return calls


def repair_lines():
    """The table of repairs, read from the RepairInfo entries of the repair catalog."""
    text = open(os.path.join(ROOT, 'src', '63-engine-repair.ps1'), encoding='utf-8').read().replace('\r\n', '\n')
    rows = []
    for m in re.finditer(r"\$r = \[RepairInfo\]::new\((.*?)\)\n(.*?)\$l\.Add\(\$r\)", text, flags=re.S):
        a = split_args(m.group(1))
        rid, title, time = literal_text(a[0]), literal_text(a[1]), literal_text(a[3])
        flags = m.group(2)
        fm = re.search(r"\$r\.For = @\((.*?)\)", flags)
        found = [literal_text(x) for x in split_args(fm.group(1))] if fm else []
        notes = []
        if '$r.Quick = $true' in flags:
            notes.append('done on the way by Fix Office for me')
        if '$r.NotOnManaged = $true' in flags:
            notes.append('never on a work or school PC')
        if '$r.Ticked = $false' in flags:
            notes.append('optional, not ticked')
        if '$r.Internet = $true' in flags:
            notes.append('needs the internet')
        restart = 'yes' if '$r.Restart = $true' in flags else ''
        offered = ', '.join('`%s`' % f for f in found) if found else 'see the notes'
        rows.append((rid, title, offered, time, restart, '; '.join(notes)))
    out = [
        '## What OfficeRescue can fix',
        '',
        'After a check, these repairs are offered for the findings in the second column. Nothing runs until the person',
        'ticks it and confirms (`-Mode Repair -Fix ID,ID` from PowerShell). Every one uses Windows\' own tools and keeps',
        'a copy of any setting it changes. `SPACE` is also offered, unticked, when 1 GB or more of old temporary files',
        'can be cleared, `RECYCLE` when the Recycle Bin holds 100 MB or more, and Office\'s own repairs in',
        '"Check and repair my Office".',
        '',
        '| Id | Repair | Offered for | Time | Restart | Notes |',
        '| --- | --- | --- | --- | --- | --- |',
    ]
    for r in rows:
        out.append('| `%s` | %s | %s | %s | %s | %s |' % r)
    out.append('')
    return out


def main():
    sections = []
    for fn in FILES:
        text = open(os.path.join(ROOT, 'src', fn), encoding='utf-8').read().replace('\r\n', '\n')
        for cm in re.finditer(r"^class (\w+) : DiagCheck \{(.*?)^\}", text, flags=re.S | re.M):
            cls, body = cm.group(1), cm.group(2)
            tm = re.search(r"\$this\.Title = '([^']+)'", body)
            title = tm.group(1) if tm else cls
            rows = []
            for call in find_calls(body):
                a = split_args(call)
                if len(a) < 3:
                    continue
                m = re.match(r"^'([A-Z0-9.]+)'$", a[0])
                if not m:
                    continue
                sev = re.sub(r'.*::', '', a[1])
                blocking = len(a) >= 6 and a[5].strip() == '$true'
                rows.append((m.group(1), sev, literal_text(a[2]), blocking))
            pm = re.findall(r"\$this\.Pass\('([A-Z0-9.]+)', '((?:[^']|'')*)'\)", body)
            for pid, ptxt in pm:
                rows.append((pid, 'Pass', ptxt.replace("''", "'"), False))
            sections.append((title, rows))

    total = sum(len(r) for _, r in sections)
    lines = [
        '# What OfficeRescue checks',
        '',
        'This list is generated from the source (`python3 tools/make_check_list.py`), so it matches the code.',
        'Severity: **Critical** and **Fail** are problems that usually explain a failed install, **Warn** is worth knowing,',
        '**Info** is context, **Pass** is a check that came out fine. A finding marked "stops the install" blocks `Auto`, `Clean` and `Install`',
        'until it is fixed (or you press "Try anyway" / use `-Force`).',
        '',
        '%d findings in %d checks.' % (total, len(sections)),
        '',
    ]
    for title, rows in sections:
        lines.append('## ' + title)
        lines.append('')
        if not rows:
            lines.append('Collects facts for the report; no findings of its own.')
            lines.append('')
            continue
        lines.append('| Id | Level | What it means | Stops the install |')
        lines.append('| --- | --- | --- | --- |')
        for fid, sev, txt, blocking in rows:
            lines.append('| `%s` | %s | %s | %s |' % (fid, sev, txt.replace('|', '/'), 'yes' if blocking else ''))
        lines.append('')
    lines.extend(repair_lines())
    out = os.path.join(ROOT, 'docs', 'WHAT-IT-CHECKS.md')
    os.makedirs(os.path.dirname(out), exist_ok=True)
    with open(out, 'w', encoding='utf-8', newline='\n') as f:
        f.write('\n'.join(lines))
    print('wrote %s (%d findings, %d checks)' % (out, total, len(sections)))
    return 0


if __name__ == '__main__':
    sys.exit(main())
