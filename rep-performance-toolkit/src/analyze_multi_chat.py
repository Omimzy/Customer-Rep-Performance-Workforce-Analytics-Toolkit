#!/usr/bin/env python3
"""
Multi-chat WhatsApp analysis, organised per customer rep.

Usage:
  python analyze_multi_chat.py --chats chats/ --out report.xlsx [--roster roster.csv] [--start 7 --end 21 --target 15]

Naming convention (no roster needed): add the word 'reps' to every customer rep's name in the chats
(e.g. 'Zainab Senior reps'); supervisors are detected by the word 'supervisor'. Use identical spelling in every group.

Folder 'chats/' holds one exported .txt per group (file name = group name).
roster.csv columns: rep_name, role (Rep or Supervisor), aliases (semicolon-separated display names,
phone numbers or @-mention names the person appears under in any group).

Pipeline: parse every chat -> map senders to reps via the roster -> mask personal data ->
detect seller requests -> credit each request to the rep(s) tagged (else the first responder) ->
measure each rep's own reply time -> classify reply quality -> write one workbook with a summary,
a per-group view, an assignments table and one sheet per rep.
Needs analyze_whatsapp_chat.py in the same folder.
"""
import re, csv, glob, os, argparse, statistics
from collections import defaultdict
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from analyze_whatsapp_chat import parse, clean, text_only, mask_phone, LOW, ACTION, TIMEREF, REQ_WORDS, THANKS

norm = lambda s: re.sub(r'\s+', ' ', re.sub(r'[^\w\s]|_', '', s.lower())).strip()
digits = lambda s: re.sub(r'\D', '', s)

def load_roster(path):
    reps = []
    for r in csv.DictReader(open(path, encoding='utf-8-sig')):
        al = [r['rep_name']] + [x.strip() for x in (r.get('aliases') or '').split(';') if x.strip()]
        reps.append(dict(name=r['rep_name'].strip(), role=(r.get('role') or 'Rep').strip().title(), aliases=al))
    return reps

def main():
    ap = argparse.ArgumentParser(); ap.add_argument('--chats', required=True); ap.add_argument('--roster', default=None, help='optional CSV; if omitted, reps are detected by the word "reps" in their name')
    ap.add_argument('--rep-tag', default='reps?', help='regex for the word that marks a customer rep (default: rep or reps)')
    ap.add_argument('--supervisor-tag', default='supervisor')
    ap.add_argument('--out', default='rep_report.xlsx'); ap.add_argument('--start', type=int, default=9)
    ap.add_argument('--end', type=int, default=18); ap.add_argument('--target', type=int, default=15)
    a = ap.parse_args()
    files = sorted(glob.glob(os.path.join(a.chats, '*.txt'))); assert files, 'No .txt files found'
    raw = [(os.path.splitext(os.path.basename(fp))[0], parse(fp)) for fp in files]
    rep_re = re.compile(r'\b(?:' + a.rep_tag + r')\b', re.I); sup_re = re.compile(a.supervisor_tag, re.I)
    tail = re.compile(r'\s*\b(?:' + a.rep_tag + r')\b\s*$', re.I)
    label = lambda x: re.sub(r"\s+", ' ', re.sub(r"[^\w\s'.&-]|_", '', tail.sub('', x))).strip()
    MENTION = re.compile(r'@([^@\n]{1,60}?)\s*\b(?:' + a.rep_tag + r')\b', re.I)
    if a.roster:
        roster = load_roster(a.roster)
    else:
        found = {}
        for grp, gm in raw:
            for m in gm:
                if rep_re.search(m['sender']): found.setdefault(norm(label(m['sender'])), dict(name=label(m['sender']), role='Rep'))
                elif sup_re.search(m['sender']): found.setdefault(norm(label(m['sender'])), dict(name=label(m['sender']), role='Supervisor'))
                for x in MENTION.findall(m['body']): found.setdefault(norm(label(x)), dict(name=label(x), role='Rep'))
        roster = [dict(name=v['name'], role=v['role'], aliases=[v['name']]) for v in sorted(found.values(), key=lambda v: (v['role'], v['name']))]
        assert roster, 'No reps detected. Add "reps" to each rep name in the chats, or pass --roster.'
    byname = {r['name']: r for r in roster}; bynorm = {norm(r['name']): r['name'] for r in roster}
    def sender_rep(sender):
        if not a.roster:
            return bynorm.get(norm(label(sender))) if (rep_re.search(sender) or sup_re.search(sender)) else None
        sn, sd = norm(sender), digits(sender)
        for r in roster:
            for al in r['aliases']:
                ad = digits(al)
                if len(ad) >= 9 and sd.endswith(ad[-9:]): return r['name']
                an = norm(al)
                if len(an) >= 3 and an in sn: return r['name']
        return None
    def mentioned(body):
        if not a.roster:
            return list(dict.fromkeys(bynorm[norm(label(x))] for x in MENTION.findall(body) if norm(label(x)) in bynorm))
        low = body.lower(); out = []
        for r in roster:
            if any(re.search(r'@[^\w]*' + re.escape(al.lower()), low) for al in r['aliases'] if not digits(al)): out.append(r['name'])
        return out
    msgs = []; unmapped = defaultdict(int); sellers = {}
    for grp, gm in raw:
        for m in gm:
            m['group'] = grp; m['rep'] = sender_rep(m['sender']); m['staff'] = m['rep'] is not None
            if not m['staff'] and not re.match(r'^\+?[\d\s-]{8,}$', m['sender']): unmapped[(grp, m['sender'])] += 1
            m['text'] = text_only(m['body']); m['media_only'] = not m['text']; m['order'] = 'Order number:' in m['body']
            msgs.append(m)
    msgs.sort(key=lambda m: m['t'])
    seller_label = lambda s: sellers.setdefault(s, f'Seller {len(sellers)+1:03d} ({mask_phone(s)[-4:]})')
    bygrp = defaultdict(list)
    for m in msgs: bygrp[m['group']].append(m)
    requests, assigns = [], []
    for grp, gm in bygrp.items():
        for i, m in enumerate(gm):
            if m['staff'] or m['media_only'] or THANKS.match(m['text']): continue
            tagged = mentioned(m['body'])
            if not (m['order'] or tagged or REQ_WORDS.search(m['text'])): continue
            later = [n for n in gm[i+1:] if n['staff'] and not n['media_only'] and (n['t'] - m['t']).total_seconds() <= 12*3600]
            first = later[0] if later else None
            mins = lambda n: round((n['t'] - m['t']).total_seconds()/60, 1) if n else None
            inh = 'Yes' if a.start <= m['t'].hour < a.end else 'No'
            snip = clean(m['body']); kind = 'Order post' if m['order'] else 'Follow-up / request'
            tagged_reps = [t for t in tagged if byname[t]['role'] == 'Rep']
            requests.append([m['t'], grp, seller_label(m['sender']), kind, '; '.join(tagged_reps) or '(none)', first['rep'] if first else '(no reply)', mins(first), inh, snip])
            if tagged_reps:
                for rp in tagged_reps:
                    own = next((n for n in later if n['rep'] == rp), None)
                    assigns.append([m['t'], grp, kind, rp, 'Tagged', mins(own), 'Yes' if first and first['rep'] == rp else 'No', inh, snip])
            elif first:
                assigns.append([m['t'], grp, kind, first['rep'], 'First responder', mins(first), 'Yes', inh, snip])
    # quality + per-rep message lists
    q = defaultdict(lambda: dict(msgs=0, text=0, low=0, info=0, groups=set())); repmsgs = defaultdict(list); review = []
    for m in msgs:
        if not m['staff']: continue
        d = q[m['rep']]; d['msgs'] += 1; d['groups'].add(m['group'])
        if m['media_only']: continue
        d['text'] += 1; t = m['text'].lower().strip(' .!'); flag = 'Neutral'
        if t in LOW or len(m['text'].split()) <= 2:
            d['low'] += 1; flag = 'Low-value'; review.append((m['t'], m['rep'], m['group'], 'Low-value reply', clean(m['body'])))
        elif ACTION.search(m['text']) and (TIMEREF.search(m['text']) or len(m['text'].split()) >= 8): d['info'] += 1; flag = 'Informative (proxy)'
        repmsgs[m['rep']].append((m['t'], m['group'], clean(m['body']), flag))
    for r in assigns:
        if r[4] == 'Tagged' and r[7] == 'Yes':
            if r[5] is None: review.append((r[0], r[3], r[1], 'Tagged but never replied (12h)', r[8]))
            elif r[5] > 60: review.append((r[0], r[3], r[1], f'Slow own reply ({int(r[5])} min)', r[8]))
    review.sort(key=lambda x: x[0])
    # workbook
    fn = lambda **k: Font(name='Arial', size=10, **k); hf = PatternFill('solid', fgColor='0B3C49')
    box = Border(*(Side(style='thin', color='C9D8D5'),)*4)
    def header(ws, row, vals):
        for j, v in enumerate(vals, 1):
            c = ws.cell(row=row, column=j, value=v); c.font = fn(bold=True, color='FFFFFF'); c.fill = hf
            c.alignment = Alignment(wrap_text=True, horizontal='center', vertical='center'); c.border = box
    def widths(ws, ws_w):
        for col, w in zip('ABCDEFGHIJKLMNOP', ws_w): ws.column_dimensions[col].width = w
    wb = Workbook(); S = wb.active; S.title = 'Summary'
    S['A1'] = 'Customer Rep Chat Analysis'; S['A1'].font = Font(name='Arial', size=14, bold=True, color='0B3C49')
    S['A2'] = f"{len(files)} group chats | {len(msgs)} messages | {msgs[0]['t']:%d %b %Y} to {msgs[-1]['t']:%d %b %Y} | {len(requests)} requests"; S['A2'].font = fn(italic=True)
    S['A4'] = 'Target response time (minutes)'; S['A4'].font = fn(bold=True); S['B4'] = a.target; S['B4'].font = fn(color='0000FF')
    S['C4'] = 'Edit to recalculate Speed. Only requests posted in working hours count.'; S['C4'].font = fn(italic=True)
    S['A5'] = 'Working hours assumed'; S['A5'].font = fn(bold=True); S['B5'] = f'{a.start}:00-{a.end}:00'; S['B5'].font = fn(color='0000FF')
    header(S, 7, ['Rep', 'Role', 'Tagged requests (in hours)', 'Own reply within target', 'Speed score (0-100)', 'Tagged, never replied', 'Average own reply (min)', 'Median own reply (min, script)', 'Requests replied to first (all, in hours)', 'Staff messages', 'Text messages', 'Low-value replies', 'Informative replies (proxy)', 'Low-value share', 'Groups active'])
    S.row_dimensions[7].height = 48
    nA = max(len(assigns) + 1, 2); AS = lambda c: f"Assignments!${c}$2:${c}${nA}"
    nR = max(len(requests) + 1, 2); RQ = lambda c: f"Requests!${c}$2:${c}${nR}"
    reps = [r for r in roster]
    for i, r in enumerate(reps):
        row = 8 + i; nm = r['name']; d = q[nm]
        own = [x[5] for x in assigns if x[3] == nm and x[4] == 'Tagged' and x[7] == 'Yes' and x[5] is not None]
        vals = [nm, r['role'], f'=COUNTIFS({AS("D")},A{row},{AS("E")},"Tagged",{AS("H")},"Yes")',
                f'=COUNTIFS({AS("D")},A{row},{AS("E")},"Tagged",{AS("H")},"Yes",{AS("F")},"<="&$B$4)',
                f'=IF(C{row}=0,"",ROUND(D{row}/C{row}*100,1))',
                f'=C{row}-COUNTIFS({AS("D")},A{row},{AS("E")},"Tagged",{AS("H")},"Yes",{AS("F")},">=0")',
                f'=IF(C{row}-F{row}=0,"",ROUND(AVERAGEIFS({AS("F")},{AS("D")},A{row},{AS("E")},"Tagged",{AS("H")},"Yes"),1))',
                round(statistics.median(own), 1) if own else None,
                f'=COUNTIFS({RQ("F")},A{row},{RQ("H")},"Yes")',
                d['msgs'], d['text'], d['low'], d['info'], f'=IF(K{row}=0,"",L{row}/K{row})', ', '.join(sorted(d['groups']))]
        for j, v in enumerate(vals, 1):
            c = S.cell(row=row, column=j, value=v); c.font = fn(color='0000FF' if j in (8, 10, 11, 12, 13) else '000000'); c.border = box
            if 2 < j < 15: c.alignment = Alignment(horizontal='center')
        S.cell(row=row, column=14).number_format = '0%'
    e = 8 + len(reps) + 1
    S.cell(row=e, column=1, value='SUPERVISOR VIEW: group coverage').font = fn(bold=True)
    header(S, e+1, ['Group', '', 'Requests (in hours)', 'Replied within target', 'Within-target %', 'No staff reply (12h)'])
    for k, g in enumerate(sorted(bygrp)):
        row = e + 2 + k
        vals = [g, None, f'=COUNTIFS({RQ("B")},A{row},{RQ("H")},"Yes")', f'=COUNTIFS({RQ("B")},A{row},{RQ("H")},"Yes",{RQ("G")},"<="&$B$4)',
                f'=IF(C{row}=0,"",ROUND(D{row}/C{row}*100,1))', f'=C{row}-COUNTIFS({RQ("B")},A{row},{RQ("H")},"Yes",{RQ("G")},">=0")']
        for j, v in enumerate(vals, 1):
            c = S.cell(row=row, column=j, value=v); c.font = fn(); c.border = box
            if j > 2: c.alignment = Alignment(horizontal='center')
    n0 = e + 3 + len(bygrp)
    notes = ['NOTES AND LIMITS',
     'WARNING: if sellers tag every staff member on every order (blanket tagging), tag-based Speed unfairly penalises reps who are tagged but not assigned. Compare it with Requests replied to first, and set clear group or shift ownership before rating individuals.',
     'Requests are credited to the rep(s) tagged in the message; if no rep is tagged, to the first staff responder. Supervisors tagged alongside reps are not credited.',
     'Own reply = the first text reply from that rep within 12 hours. WhatsApp exports do not link replies to messages, so this is an approximation. Review the Needs Review sheet.',
     'Blue cells are script outputs from text classification. Informative replies are a keyword proxy; supervisors must still sample-read chats for attitude and update quality.',
     'Phone numbers are masked and customer name, address and phone lines are removed from every snippet. Treat this workbook as confidential.',
     'Check the Unmapped Senders sheet: anyone listed there is treated as a seller. Add them to the roster if they are staff.']
    for k, t in enumerate(notes): S.cell(row=n0+k, column=1, value=t).font = fn(bold=(k == 0), italic=(k > 0))
    widths(S, (30, 12, 14, 14, 13, 13, 14, 14, 14, 11, 11, 11, 14, 11, 36)); S.freeze_panes = 'A8'
    # ---- Rep Comparison sheet
    from openpyxl.chart import BarChart, Reference
    from openpyxl.formatting.rule import CellIsRule
    rep_rows = [(8 + i, r['name']) for i, r in enumerate(roster) if r['role'] == 'Rep']
    C = wb.create_sheet('Rep Comparison', 1); n = len(rep_rows); f0, fl = 7, 6 + n
    C['A1'] = 'Rep Comparison: how reps rank against each other'; C['A1'].font = Font(name='Arial', size=14, bold=True, color='0B3C49')
    C['A2'] = 'Rankings are relative to the team, not an absolute rating. Only reps with enough data are ranked. Read the notes below before using them.'; C['A2'].font = fn(italic=True)
    C['A4'] = 'Minimum tagged requests to be ranked'; C['A4'].font = fn(bold=True); C['B4'] = 20; C['B4'].font = fn(color='0000FF')
    header(C, 6, ['Rep', 'Enough data?', 'Speed score (0-100)', 'Median own reply (min)', 'No-reply rate', 'Low-value share', 'Informative share', 'Workload: replied first', 'Rank: Speed', 'Rank: Reply time', 'Rank: No-reply', 'Rank: Low-value', 'Rank: Informative', 'Average rank', 'Overall position', 'Team position'])
    C.row_dimensions[6].height = 44
    rg = lambda col: f'${col}${f0}:${col}${fl}'
    for k, (sr, nm) in enumerate(rep_rows):
        r = f0 + k
        F = [f'=Summary!A{sr}', f'=IF(Summary!C{sr}>=$B$4,"Yes","No")', f'=Summary!E{sr}', f'=Summary!H{sr}',
             f'=IF(Summary!C{sr}=0,"",Summary!F{sr}/Summary!C{sr})', f'=Summary!N{sr}',
             f'=IF(Summary!K{sr}=0,"",Summary!M{sr}/Summary!K{sr})', f'=Summary!I{sr}',
             f'=IF(AND(B{r}="Yes",ISNUMBER(C{r})),COUNTIFS({rg("B")},"Yes",{rg("C")},">"&C{r})+1,"")',
             f'=IF(AND(B{r}="Yes",ISNUMBER(D{r})),COUNTIFS({rg("B")},"Yes",{rg("D")},"<"&D{r})+1,"")',
             f'=IF(AND(B{r}="Yes",ISNUMBER(E{r})),COUNTIFS({rg("B")},"Yes",{rg("E")},"<"&E{r})+1,"")',
             f'=IF(AND(B{r}="Yes",ISNUMBER(F{r})),COUNTIFS({rg("B")},"Yes",{rg("F")},"<"&F{r})+1,"")',
             f'=IF(AND(B{r}="Yes",ISNUMBER(G{r})),COUNTIFS({rg("B")},"Yes",{rg("G")},">"&G{r})+1,"")',
             f'=IFERROR(AVERAGE(I{r}:M{r}),"")',
             f'=IF(N{r}="","",COUNTIFS({rg("N")},"<"&N{r})+1)',
             f'=IF(O{r}="","Not ranked (low volume)",IF(O{r}<=ROUNDUP(COUNT({rg("N")})/3,0),"Top third",IF(O{r}>COUNT({rg("N")})-ROUNDUP(COUNT({rg("N")})/3,0),"Bottom third","Middle")))']
        for j, v in enumerate(F, 1):
            c = C.cell(row=r, column=j, value=v); c.border = box
            c.font = fn(color='008000' if j in (1, 3, 4, 6, 8) else '000000', bold=(j in (1, 15, 16)))
            if j > 1: c.alignment = Alignment(horizontal='center')
            if j in (5, 6, 7): c.number_format = '0%'
            if j in (3, 4, 14): c.number_format = '0.0'
    C.conditional_formatting.add(f'P{f0}:P{fl}', CellIsRule(operator='equal', formula=['"Top third"'], fill=PatternFill('solid', bgColor='C6EFCE', fgColor='C6EFCE')))
    C.conditional_formatting.add(f'P{f0}:P{fl}', CellIsRule(operator='equal', formula=['"Bottom third"'], fill=PatternFill('solid', bgColor='FFC7CE', fgColor='FFC7CE')))
    ch = BarChart(); ch.type = 'col'; ch.title = 'Speed score by rep'; ch.y_axis.title = 'Score (0-100)'; ch.legend = None
    ch.add_data(Reference(C, min_col=3, min_row=6, max_row=fl), titles_from_data=True); ch.set_categories(Reference(C, min_col=1, min_row=f0, max_row=fl))
    ch.height, ch.width = 7.5, 16; C.add_chart(ch, f'A{fl + 3}')
    cn = fl + 19
    for k, t in enumerate(['HOW THE RANKING WORKS',
        'Five measures are ranked: Speed (higher is better), Reply time, No-reply rate and Low-value share (lower is better), and Informative share (higher is better). Rank 1 is best.',
        'Average rank is the mean of the five ranks. Overall position ranks reps by that average. Top, Middle and Bottom third are positions within your team, not pass or fail marks.',
        'Workload (requests replied to first) is shown for context only and is not ranked, so reps who carry more of the load are not penalised.',
        'Reps with fewer tagged requests than the blue minimum above are shown but not ranked, because small samples are unreliable. Change the minimum to suit your volume.',
        'If sellers tag every rep on every order, tag-based measures are unfair to reps who were not assigned. Use this sheet to start conversations, then read Needs Review and the rep sheets before any rating.',
        'Supervisors are not ranked here.']):
        C.cell(row=cn + k, column=1, value=t).font = fn(bold=(k == 0), italic=(k > 0))
    widths(C, (28, 11, 12, 13, 11, 11, 11, 12, 9, 10, 10, 10, 11, 10, 10, 22))
    C.freeze_panes = 'B7'
    G = wb.create_sheet('Requests'); header(G, 1, ['Posted at', 'Group', 'Seller', 'Type', 'Tagged reps', 'First staff responder', 'Minutes to first staff reply', 'In working hours?', 'Message (masked)'])
    for i, r in enumerate(requests, 2):
        for j, v in enumerate(r, 1):
            c = G.cell(row=i, column=j, value=v); c.font = fn()
            if j == 1: c.number_format = 'dd mmm yyyy hh:mm'
    widths(G, (18, 20, 20, 18, 28, 24, 14, 12, 90)); G.freeze_panes = 'A2'
    A = wb.create_sheet('Assignments'); header(A, 1, ['Posted at', 'Group', 'Type', 'Rep credited', 'Basis', 'Minutes until this rep replied', 'Rep replied first?', 'In working hours?', 'Message (masked)'])
    for i, r in enumerate(assigns, 2):
        for j, v in enumerate(r, 1):
            c = A.cell(row=i, column=j, value=v); c.font = fn()
            if j == 1: c.number_format = 'dd mmm yyyy hh:mm'
    widths(A, (18, 20, 18, 26, 16, 16, 14, 12, 90)); A.freeze_panes = 'A2'
    R = wb.create_sheet('Needs Review'); header(R, 1, ['Time', 'Rep', 'Group', 'Flag', 'Message (masked)'])
    for i, r in enumerate(review, 2):
        for j, v in enumerate(r, 1):
            c = R.cell(row=i, column=j, value=v); c.font = fn()
            if j == 1: c.number_format = 'dd mmm yyyy hh:mm'
    widths(R, (18, 26, 20, 30, 100))
    U = wb.create_sheet('Unmapped Senders'); header(U, 1, ['Group', 'Sender name', 'Messages'])
    for i, ((g, s), n) in enumerate(sorted(unmapped.items()), 2):
        for j, v in enumerate((g, s, n), 1): U.cell(row=i, column=j, value=v).font = fn()
    widths(U, (24, 36, 12))
    D = wb.create_sheet('Detected Reps'); header(D, 1, ['Name', 'Role', 'Messages', 'Groups where they posted', 'Note'])
    for i, r in enumerate(roster, 2):
        d = q[r['name']]
        for j, v in enumerate((r['name'], r['role'], d['msgs'], ', '.join(sorted(d['groups'])), 'Never posted (tagged only)' if d['msgs'] == 0 else ''), 1): D.cell(row=i, column=j, value=v).font = fn()
    widths(D, (30, 12, 10, 50, 28))
    used = set()
    for r in reps:
        base = ('Rep - ' + re.sub(r'[^\w ]|_', '', r['name']).strip())[:28]; nm = base; k = 2
        while nm in used: nm = f'{base[:26]} {k}'; k += 1
        used.add(nm); W = wb.create_sheet(nm); header(W, 1, ['Time', 'Group', 'Message (masked)', 'Flag'])
        for i, (t, g, tx, fl) in enumerate(sorted(repmsgs[r['name']]), 2):
            for j, v in enumerate((t, g, tx, fl), 1):
                c = W.cell(row=i, column=j, value=v); c.font = fn()
                if j == 1: c.number_format = 'dd mmm yyyy hh:mm'
        widths(W, (18, 20, 100, 20)); W.freeze_panes = 'A2'
    wb.save(a.out); print(f'Saved {a.out}: {len(files)} chats, {len(requests)} requests, {len(assigns)} assignments, {len(review)} to review')
    if unmapped: print('Unmapped senders treated as sellers:', sorted({s for _, s in unmapped}))

if __name__ == '__main__': main()
