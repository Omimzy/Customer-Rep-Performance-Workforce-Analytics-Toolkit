#!/usr/bin/env python3
"""
Analyse an exported WhatsApp group chat (.txt, 'Without media') for customer-rep KPIs.

Usage:
  python analyze_whatsapp_chat.py chat.txt --out chat_analysis.xlsx \
      [--staff "Zainab Senior,Junias Cushy Access"] [--start 7] [--end 21]

What it does
  * Parses the export (iPhone and Android formats).
  * Masks phone numbers and drops customer name/address/phone lines from every snippet.
  * Treats every seller/closer message that posts an order or asks for action as a REQUEST,
    and finds the first substantive staff reply after it (response time in minutes).
  * Classifies staff messages as low-value ("Noted", "Okay"...) or informative (action/time words).
  * Writes an Excel workbook whose Speed % formulas recalculate if you change the target minutes.

Limits (read these)
  * WhatsApp exports do not show which message a reply is answering, so "first staff reply
    after the request" is an approximation. Spot-check the 'Needs Review' sheet.
  * Update quality flags are a keyword proxy. A supervisor must still read a sample.
  * Staff = every sender whose name is not a phone number, unless you pass --staff.
"""
import re, sys, argparse, statistics, datetime as dt
from collections import defaultdict
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

IOS = re.compile(r'^\[(\d{1,2}/\d{1,2}/\d{2,4}), (\d{1,2}:\d{2}(?::\d{2})?\s?[AP]M)\] (.*?): ', re.M)
AND = re.compile(r'^(\d{1,2}/\d{1,2}/\d{2,4}), (\d{1,2}:\d{2}(?::\d{2})?\s?[AP]M) - (.*?): ', re.M)
MEDIA = re.compile(r'<(?:sticker|image|video|audio|gif|document|album message|Media)[^>]*>|This message was deleted|<This message was edited>|null', re.I)
PHONE = re.compile(r'(?:\+?234|0)[\s-]?\d{3}[\s-]?\d{3}[\s-]?\d{4}|\+?\d[\d\s-]{9,}\d')
PII_LINE = re.compile(r'^\s*(Customer name|Customer address|Phone number|Whatsapp number|Closer phone|Closer name|Additional information|\s*- Alternative Number).*$', re.I | re.M)
LOW = {"noted","ok","okay","thanks","thank you","thank you.","noted.","k","alright","on it","will check","ok sir","okay sir","noted sir","yes","no"}
ACTION = re.compile(r'\b(call(?:ed|ing)?|confirm(?:ed|ing)?|check(?:ing|ed)?|rider|dispatch(?:ed)?|deliver(?:ed|ing|y)?|follow(?:ing)? up|process(?:ing)?|on its way|on his way|will|tagged|updated|marked|restock|available)\b', re.I)
TIMEREF = re.compile(r'\b(\d{1,2}(:\d{2})?\s?(am|pm)|today|tonight|tomorrow|morning|afternoon|evening|by \d|within|minutes?|hours?)\b', re.I)
REQ_WORDS = re.compile(r'\b(crm|tag|call|deliver|receipt|confirm|status|update|rider|follow|reach|reachable|available|process|pay|paid)\b', re.I)
THANKS = re.compile(r'^\W*(thank(s| you)|ok(ay)?|noted|alright)\W*$', re.I)

def parse_dt(d, t):
    t = t.replace('\u202f', ' ').strip()
    for df in ('%m/%d/%y', '%m/%d/%Y', '%d/%m/%y', '%d/%m/%Y'):
        for tf in ('%I:%M:%S %p', '%I:%M %p'):
            try: return dt.datetime.strptime(f'{d} {t}', f'{df} {tf}')
            except ValueError: pass
    raise ValueError(f'Unrecognised date: {d} {t}')

def parse(path):
    txt = open(path, encoding='utf-8').read().replace('\u202f', ' ')
    pat = IOS if len(IOS.findall(txt)) >= len(AND.findall(txt)) else AND
    ms = list(pat.finditer(txt)); out = []
    for i, m in enumerate(ms):
        end = ms[i+1].start() if i+1 < len(ms) else len(txt)
        out.append(dict(t=parse_dt(m.group(1), m.group(2)), sender=m.group(3).strip(), body=txt[m.end():end].strip()))
    return out

def mask_phone(s): return re.sub(r'\d(?=\d{3})', 'x', s)
def clean(body, n=170):
    b = PII_LINE.sub('', body); b = PHONE.sub('<phone>', b); b = re.sub(r'\s*\n\s*', ' | ', b).strip(' |')
    b = re.sub(r'(\| ){2,}', '| ', b)
    return (b[:n] + '...') if len(b) > n else b
def text_only(body): return re.sub(r'@\S+', '', MEDIA.sub('', body)).strip()

def main():
    ap = argparse.ArgumentParser(); ap.add_argument('chat'); ap.add_argument('--out', default='chat_analysis.xlsx')
    ap.add_argument('--staff', default=''); ap.add_argument('--start', type=int, default=9); ap.add_argument('--end', type=int, default=18)
    ap.add_argument('--target', type=int, default=15, help='default target minutes for the Speed score')
    a = ap.parse_args()
    msgs = parse(a.chat)
    is_phone = lambda s: bool(re.match(r'^\+?[\d\s-]{8,}$', s))
    staff = {s.strip() for s in a.staff.split(',') if s.strip()} or {m['sender'] for m in msgs if not is_phone(m['sender'])}
    print('Staff detected (check this list, override with --staff):'); [print('  -', s) for s in sorted(staff)]
    sellers = {}
    def seller_label(s):
        return sellers.setdefault(s, f'Seller {len(sellers)+1:02d} ({mask_phone(s)[-4:]})')
    staff_first = {s: s.split()[0].lower().lstrip('@~') for s in staff}
    for m in msgs:
        m['staff'] = m['sender'] in staff; m['text'] = text_only(m['body']); m['media_only'] = not m['text']
        m['order'] = 'Order number:' in m['body']
    # requests
    reqs = []
    for i, m in enumerate(msgs):
        if m['staff'] or m['media_only']: continue
        mentions = [x.lower() for x in re.findall(r'@\S+', m['body'])]
        tags_staff = any(any(f in x for f in staff_first.values()) or 'supervisor' in x or 'access' in x for x in mentions)
        if THANKS.match(m['text']): continue
        if not (m['order'] or tags_staff or REQ_WORDS.search(m['text'])): continue
        reply = next((n for n in msgs[i+1:] if n['staff'] and not n['media_only']), None)
        mins = None; resp = '(no reply)'
        if reply and (reply['t'] - m['t']).total_seconds() <= 12*3600:
            mins = round((reply['t'] - m['t']).total_seconds()/60, 1); resp = reply['sender']
        h = m['t'].hour
        reqs.append(dict(t=m['t'], seller=seller_label(m['sender']), kind='Order post' if m['order'] else 'Follow-up / chaser',
                         snippet=clean(m['body']), resp=resp, reply_t=reply['t'] if mins is not None else None, mins=mins,
                         inhrs='Yes' if a.start <= h < a.end else 'No'))
    # staff quality
    q = defaultdict(lambda: dict(msgs=0, subst=0, low=0, info=0, role='Supervisor' if False else 'Rep'))
    review = []
    for m in msgs:
        if not m['staff']: continue
        d = q[m['sender']]; d['role'] = 'Supervisor' if 'supervisor' in m['sender'].lower() else 'Rep'
        d['msgs'] += 1
        if m['media_only']: continue
        d['subst'] += 1; txt = m['text'].lower().strip(' .!')
        info = bool(ACTION.search(m['text'])) and (bool(TIMEREF.search(m['text'])) or len(m['text'].split()) >= 8)
        if txt in LOW or len(m['text'].split()) <= 2:
            d['low'] += 1; review.append((m['t'], m['sender'], 'Low-value reply', clean(m['body'])))
        elif info: d['info'] += 1
    for r in reqs:
        if r['mins'] is None and r['inhrs'] == 'Yes': review.append((r['t'], r['resp'], 'No staff reply within 12h', r['snippet']))
        elif r['mins'] is not None and r['mins'] > 60 and r['inhrs'] == 'Yes': review.append((r['t'], r['resp'], f"Slow reply ({int(r['mins'])} min)", r['snippet']))
    review.sort(key=lambda x: x[0])
    # workbook
    F = 'Arial'; fn = lambda **k: Font(name=F, size=10, **k)
    hf = PatternFill('solid', fgColor='0B3C49'); box = Border(*(Side(style='thin', color='C9D8D5'),)*4)
    wb = Workbook(); ws = wb.active; ws.title = 'Summary'
    ws['A1'] = 'WhatsApp Chat Analysis - Customer Rep KPIs'; ws['A1'].font = Font(name=F, size=14, bold=True, color='0B3C49')
    ws['A2'] = f"Period: {msgs[0]['t']:%d %b %Y} to {msgs[-1]['t']:%d %b %Y}  |  {len(msgs)} messages  |  {len(reqs)} requests analysed"; ws['A2'].font = fn(italic=True)
    ws['A4'] = 'Target response time (minutes)'; ws['A4'].font = fn(bold=True); ws['B4'] = a.target; ws['B4'].font = fn(color='0000FF')
    ws['C4'] = 'Edit this blue cell; Speed % recalculates. Only requests posted inside working hours count.'; ws['C4'].font = fn(italic=True)
    ws['A5'] = 'Working hours assumed'; ws['A5'].font = fn(bold=True); ws['B5'] = f'{a.start}:00-{a.end}:00'; ws['B5'].font = fn(color='0000FF')
    H = ['Staff member', 'Role', 'Requests answered (in hours)', 'Answered within target', 'Speed score (0-100)', 'Average reply (min)', 'Median reply (min, script)', 'Staff messages', 'Text messages', 'Low-value replies', 'Informative replies (proxy)', 'Low-value share']
    for j, h in enumerate(H, 1):
        c = ws.cell(row=7, column=j, value=h); c.font = fn(bold=True, color='FFFFFF'); c.fill = hf; c.alignment = Alignment(wrap_text=True, horizontal='center', vertical='center'); c.border = box
    ws.row_dimensions[7].height = 44
    n = len(reqs); last = max(n + 1, 2)
    rngR, rngM, rngH = f"Requests!$D$2:$D${last}", f"Requests!$F$2:$F${last}", f"Requests!$G$2:$G${last}"
    by_resp = defaultdict(list)
    for r in reqs:
        if r['mins'] is not None and r['inhrs'] == 'Yes': by_resp[r['resp']].append(r['mins'])
    order = sorted(q, key=lambda s: -q[s]['msgs'])
    for i, s in enumerate(order):
        r = 8 + i; d = q[s]; med = round(statistics.median(by_resp[s]), 1) if by_resp[s] else None
        vals = [s, d['role'],
                f'=COUNTIFS({rngR},A{r},{rngH},"Yes",{rngM},">=0")',
                f'=COUNTIFS({rngR},A{r},{rngH},"Yes",{rngM},"<="&$B$4)',
                f'=IF(C{r}=0,"",ROUND(D{r}/C{r}*100,1))',
                f'=IF(C{r}=0,"",ROUND(AVERAGEIFS({rngM},{rngR},A{r},{rngH},"Yes"),1))',
                med, d['msgs'], d['subst'], d['low'], d['info'], f'=IF(I{r}=0,"",J{r}/I{r})']
        for j, v in enumerate(vals, 1):
            c = ws.cell(row=r, column=j, value=v); c.font = fn(color='0000FF' if j in (7, 8, 9, 10, 11) else '000000'); c.border = box
            if j > 2: c.alignment = Alignment(horizontal='center')
        ws.cell(row=r, column=12).number_format = '0%'
    e = 8 + len(order)
    ws.cell(row=e+1, column=1, value='Requests with no staff reply in 12h (in hours)').font = fn(bold=True)
    ws.cell(row=e+1, column=3, value=f'=COUNTIFS({rngR},"(no reply)",{rngH},"Yes")').font = fn()
    ws.cell(row=e+2, column=1, value='Follow-up / chaser messages from sellers').font = fn(bold=True)
    ws.cell(row=e+2, column=3, value=f'=COUNTIF(Requests!$C$2:$C${last},"Follow-up / chaser")').font = fn()
    notes = ['NOTES AND LIMITS',
        'Response time = minutes from a seller request to the first staff text reply after it. WhatsApp exports do not link replies to messages, so this is an approximation: spot-check Needs Review.',
        'Blue cells in columns G-K are script outputs (text classification), not formulas. Informative replies are a keyword proxy for good updates (action plus time); supervisors must still sample-read.',
        'A reply counts for whichever staff member replied first, even if another rep was tagged. Check tag ownership before using for individual ratings.',
        'Phone numbers are masked and customer name, address and phone lines are removed from all snippets. Treat this file as confidential.']
    for k, t in enumerate(notes):
        c = ws.cell(row=e+4+k, column=1, value=t); c.font = fn(bold=(k == 0), italic=(k > 0))
    for col, w in zip('ABCDEFGHIJKL', (30, 12, 15, 14, 13, 13, 14, 11, 11, 11, 14, 11)): ws.column_dimensions[col].width = w
    ws.freeze_panes = 'A8'
    rq = wb.create_sheet('Requests')
    for j, h in enumerate(['Posted at', 'Seller', 'Type', 'First staff responder', 'Replied at', 'Minutes to reply', 'In working hours?', 'Message (masked)'], 1):
        c = rq.cell(row=1, column=j, value=h); c.font = fn(bold=True, color='FFFFFF'); c.fill = hf; c.alignment = Alignment(wrap_text=True, horizontal='center')
    # column order: A time, B seller, C type, D responder, E reply time, F minutes, G in-hours, H snippet
    for i, r in enumerate(reqs, 2):
        for j, v in enumerate([r['t'], r['seller'], r['kind'], r['resp'], r['reply_t'], r['mins'], r['inhrs'], r['snippet']], 1):
            c = rq.cell(row=i, column=j, value=v); c.font = fn()
            if j in (1, 5) and v: c.number_format = 'dd mmm yyyy hh:mm'
    for col, w in zip('ABCDEFGH', (18, 20, 18, 26, 18, 12, 12, 90)): rq.column_dimensions[col].width = w
    rq.freeze_panes = 'A2'
    rv = wb.create_sheet('Needs Review')
    for j, h in enumerate(['Time', 'Staff / responder', 'Flag', 'Message (masked)'], 1):
        c = rv.cell(row=1, column=j, value=h); c.font = fn(bold=True, color='FFFFFF'); c.fill = hf
    for i, (t, s, fl, tx) in enumerate(review, 2):
        for j, v in enumerate([t, s, fl, tx], 1):
            c = rv.cell(row=i, column=j, value=v); c.font = fn()
            if j == 1: c.number_format = 'dd mmm yyyy hh:mm'
    for col, w in zip('ABCD', (18, 26, 26, 100)): rv.column_dimensions[col].width = w
    wb.save(a.out); print(f'Saved {a.out}: {len(reqs)} requests, {len(review)} items to review')

if __name__ == '__main__': main()
