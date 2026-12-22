cd "C:\Users\svaughn\OneDrive - St. John Fisher University\Desktop\1-on-1\automation"

.\venv\Scripts\Activate.ps1

python outlook_export.py

python tdx_export.py

transfer the json and *Steve.docx files to LLM

query:
Base on the information on the 2 json and *Steve.docx files , create a microsoft word file '2026-12-22 Steve.docx' using '1-on-1 Discussion Agenda Template.docx' as a template.

'2026-12-22 Steve.docx' should describe activities from December 8 through December 22. It should also mention tickets and requests opened previously that are still open December 22.