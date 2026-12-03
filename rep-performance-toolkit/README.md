# Rep Performance Toolkit

Tools for supervisors of customer representatives:

1. **WhatsApp chat analyser** (`src/`): reads exported group chats, sorts messages per rep, and produces an Excel report with response times, reply quality and a rep-to-rep comparison.
2. **KPI scorecard builder** (`scripts/build_kpi_scorecard.py`): builds the weighted KPI scorecard and awards workbook.
3. **Supervisor training deck builder** (`scripts/build_supervisor_deck.js`): builds the PowerPoint training slides.

> **Privacy:** real chat exports and reports contain customer and staff data. They are excluded by `.gitignore`. Keep this repository **private** and never commit real chats.

## Setup

Python 3.9+ and `pip install -r requirements.txt`. For the deck, Node.js and `npm install`.

## 1. Analyse chats

1. Export each group chat in WhatsApp: group name > Export chat > Without media.
2. Put the `.txt` files in a folder named `chats/` (file name = group name, e.g. `Group_North.txt`).
3. Add the word **reps** to the end of every customer rep's name (save them as contacts that way), for example `Zainab Senior reps`. Spell each name identically in every group. Supervisors are detected by the word `supervisor`.
4. Run:

```bash
python src/analyze_multi_chat.py --chats chats --out reports/report.xlsx
```

Options: `--start 9 --end 18` (working hours, default 9am to 6pm), `--target 15` (target reply minutes), `--roster roster.csv` (use a roster instead of the "reps" naming rule; see `examples/roster_sample.csv`).

Try it first on the fake demo data: `python src/analyze_multi_chat.py --chats examples/sample_chats --out reports/demo.xlsx`

`src/analyze_whatsapp_chat.py` analyses a single chat and is also used as a library by the multi-chat script, so keep both files in `src/`.

### Report sheets
Summary, Rep Comparison, Requests, Assignments, Needs Review, Unmapped Senders, Detected Reps, and one sheet per rep.

### Known limits
- WhatsApp exports do not link a reply to the message it answers, so reply times are approximate.
- If sellers tag every rep on every order, tag-based scores are unfair to reps who were not assigned.
- "Informative reply" is a keyword proxy. Supervisors must still read samples for attitude and quality.

## 2. Build the KPI scorecard

```bash
python scripts/build_kpi_scorecard.py
```

## 3. Build the training deck

```bash
npm install
npm run deck
```
