# Census Review Engine — Field-Census Data Quality

![Before and after](docs/portada.png)

> Reviews the field-census files a vendor delivers, validates each record against master data with 16 rules and drafts the reply with a traffic-light Excel.

## Impact

| KPI | Before | After |
|---|---|---|
| Review time per delivery | 1 h | **15 min (−75 %)** |
| Agreement with the manual review | — | **100 % on 1,255 records** |
| Rules applied | from memory | **16 explicit checks** |
| Bad records reaching the system | found after loading | **blocked before loading** |
| Ready-to-load output | built by hand | **generated with the right class codes** |

## What it does
- Finds the vendor's e-mail in Outlook (or a drop folder) and reads any of its Excel layouts.
- Compares every record with the latest master data and applies **16 rules**: not in master data, negative totals,
  empty units, changes that change nothing, class vs. units mismatch, downgrades that reduce billing, duplicates, etc.
- Classifies each row as 🟢 OK · 🟡 Review · 🔴 Return, with the reason.
- Builds a **ready-to-load sheet** with the correct class code for each record.
- Drafts a *Reply all* with the review files attached. Never sends on its own.

```mermaid
flowchart LR
  A[Vendor e-mail / folder] --> B[Read any layout]
  C[(Latest master data)] --> D[16 rules]
  B --> D
  D --> E[🟢 / 🟡 / 🔴 review Excel]
  D --> F[Ready-to-load sheet]
  E & F --> G[Reply draft]
```

## KPIs this unlocks
Vendor error rate per delivery · records returned by cause · units added per month · billing impact of
class changes.

## Run it
```bat
instalar.bat          :: creates an isolated virtual environment (first time only)
menu.bat              :: opens the menu
```
Copy `config_ejemplo.py` to `config.py` and point it to your folders.
Tests: `python -m pytest -q`

---

## About this repository
Built by **Andrés Felipe Galvis** (Industrial Engineer · Data Analyst & Automation Lead) for the commercial area of a
regulated public-services company, and published in **sanitized form with the employer's permission**: no company names,
no customer data, no credentials. Every account number, e-mail and figure in the code is synthetic. Code comments and
the console menu are in Spanish (the team's language); a Spanish write-up is in [`docs/README.es.md`](docs/README.es.md).

**Design principles used across all my tools:** drafts, never auto-send · never edit the original files ·
every run leaves an audit trail · doubtful values are flagged for a human, not guessed.

📫 [LinkedIn](https://linkedin.com/in/andresgalvis99) · [All projects](https://github.com/afgalvis29)
