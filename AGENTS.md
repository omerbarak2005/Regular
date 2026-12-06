# AGENTS.md: instructions for Codex, Claude and any coding agent

Read this whole file before changing anything in this repo.

## What this repo is
Omer Barak's deal-sourcing and analysis toolkit from an M&A advisory internship
(lower-middle-market sell-side, Paulson Investment Company, 2026), plus a personal site.
Each Python script **generates** an Excel workbook or CSV with openpyxl. The
`.xlsx` files in the repo are outputs. The `.py` files are the source of truth.

| Script | Output | What it is |
|---|---|---|
| `project_alpine.py` | `Project_Alpine_CIM.xlsx` | Deal package for Project Alpine (PNW drive-thru coffee franchise portfolio): summary, model, comps, buyer targets, ROFR strategy, outreach tracker |
| `outreach.py` | `qsr_outreach.csv` | Project Alpine buyer list + personalized outreach emails. Flags: `--priority`, `--type pe\|strategic\|family_office`, `--hunter-key`, `--output` |
| `format_excel.py` | `QSR_Outreach_Pipeline.xlsx` | Formats `qsr_outreach.csv` into a color-coded workbook |
| `pe_master_database.py` | `PE_Master_Database.xlsx` | PE buyer database across deal sectors |
| `distressed_targets.py` | `Distressed_Targets.xlsx` | Distressed / highly levered target database |
| `populate_pipeline.py` | `MA_Pipeline_Populated.xlsx` | Seed targets for the origination pipeline tab |
| `silver_tsunami.py` | `Silver_Tsunami_Pipeline.xlsx` | Retiring-owner ("boomer") business sourcing from public SBA PPP data (`--ppp`, `--naics`, `--manual`) |
| `index.html` | (none) | Personal website (static, self-contained) |
| `network_dashboard.html` | (none) | Network / relationships dashboard (static) |

## Run
```bash
pip install openpyxl        # only dependency (tested with 3.1.x, Python 3.11+)
python3 project_alpine.py   # writes next to the script
```
Every script must run from any working directory and write its output **next
to the script** (`os.path.dirname(os.path.abspath(__file__))`) or to `--output`.
Never hardcode absolute paths like `/home/user/...` or `/Users/...`.

After any change: run the script you touched, open the output (or load it with
openpyxl) and check sheet names, row counts and that no cell holds a Python
error or `None` where a value belongs. Say what you ran.

## House style for workbooks (keep it consistent)
- Font Calibri. Body 10pt, headers 11pt bold white on navy `1F3864`.
- Status colors: green `E2EFDA` (good / confirmed / P1), amber `FFF2CC`
  (watch / probable / P2), red `FCE4D6` (risk / motivated seller), gray
  `F2F2F2` (low / domain-only / P3). Dark text accents `375623` / `7F6000`.
- Freeze the header row, add an AutoFilter, set column widths, wrap long text.
- Title row + subtitle with source and date on every sheet. A Legend or Index
  sheet when colors carry meaning.
- Label estimates "est." and keep a source/notes column. Numbers as numbers
  (not strings) wherever a formula or sort might use them.

## Hard rules - mistakes that have happened before
1. **Never invent facts, contacts or emails.** Every person, email address,
   number and comp must come from a source. If unknown, leave a clearly marked
   placeholder like `[Advisory Firm]` and list it in your summary. Email
   confidence must be labeled (`confirmed` / `probable` / `domain-only`).
2. **Deal facts live in one place.** Project Alpine numbers (units, revenue,
   EBITDA, margin, ask, advisor name) must match across `project_alpine.py`,
   `outreach.py` and `qsr_outreach.csv`. If you change one, change all, or stop
   and ask. See "Open questions" below - they currently disagree.
3. **Do not confuse the firm with a person.** The firm is Paulson Investment
   Company. Check the advisor's name against the source before writing it into
   any email.
4. **Respect exclusion lists** (`REJECTED` etc. in `outreach.py`): never add an
   excluded firm back to an outreach list.
5. **Nothing is sent from here.** Scripts produce drafts and trackers only.
   Never add code that sends email or calls paid APIs without an explicit flag.
6. **This repo is public.** Do not commit API keys, personal phone numbers,
   private email threads, or new confidential deal data. Keys go in env vars
   or CLI flags, never in code.
7. Don't reformat or rename files you weren't asked to touch. Small, focused
   diffs. Keep the existing helper-function pattern (`_fill`, `_font`,
   `_border`, `_align`).

## Open questions (resolve with Omer before relying on these)
- Advisor name: `outreach.py` / `qsr_outreach.csv` say "Jim Paulson at
  [Advisory Firm]". `project_alpine.py` says "Jim O'Donnell, MD, Paulson
  Investment Company".
- Unit count: 34 (`outreach.py`) vs 35 (`project_alpine.py`).
- Adj. EBITDA: "$13M+" (`outreach.py`) vs "$13.5M" headline vs $11.9M–$12.95M
  in the model table (`project_alpine.py`).

## Writing (emails, memos, CIM text)
Write like Omer: direct, specific, numbers up front, short sentences, active
voice, short paragraphs. No em dashes, no semicolons, no hype words (delve,
unlock, leverage, cutting-edge, game-changer, powerful, remarkable and the
like). Subject lines for deal outreach follow
`[Project Name] Sector | Region | Size | Key metric | Ask`.
