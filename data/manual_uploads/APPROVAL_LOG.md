# Manual Upload Approval Log — India Macro Pulse

Per `AGENTS.md` Constraint #2 & #3, **no manual CSV drop may be ingested** unless it is documented and signed off by the Research Lead in the table below. `src/extractors/manual_intake.py` enforces that every `*.csv` file in `data/manual_uploads/` has a matching `Filename` entry below before ingestion.

| Filename | Series IDs | Source & License Status | Approved By | Approval Date | Justification |
| :--- | :--- | :--- | :--- | :--- | :--- |
| `example_lead_approved.csv` | `EXAMPLE_SERIES` | Example template entry (not a live file) | Research Lead | 2026-12-22 | Template row showing required audit columns |
