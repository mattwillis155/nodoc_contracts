# Contract Generator (proof of concept)

Turns form entries or an Excel sheet into employment agreements from Word templates.
All names and wording are invented. The templates are not legally reviewed.
Vibe-coded with assistance from Claude 5.5.

## The problem

This is a re-engineering of a simple app, built for an organisation which generated a high volume of field employment and consulting agreements across several projects and several geographies. The creation of each agreement involved copying a .docx template from a SharePoint site and manually filling in specified contract fields and merging a terms of reference document, which could prove time-consuming for larger implementations.

This build is therefore meant to reduce turnaround time and human error by directing contract creation through a single interface.

## What this does

* Single contract: a form for local hire or expat agreements
* Batch: one Excel row per person, returned as a ZIP of Word documents
* Optional clauses switch on and off
* Checks inputs before generating and reports problems by row and field
* Inserts a Word terms of reference (TOR) as Annex A

## Run on Windows

1. Install Python 3.12 from python.org.
2. Unzip this folder.
3. Double-click `run.bat`. The first run needs internet access to install packages.
4. The app opens in your browser (usually http://localhost:8501). Close the black window to stop it.

## Batch rules

* Keep the column names. Use the `Local hire` and `Expat` sheets.
* Dates: Excel dates or YYYY-MM-DD.
* Percentages: type 10 for 10%.
* A blank allowance switch means No. `overtime\\\_exempt` must be Yes or No.
* `tor\\\_file` must match the name of an uploaded `.docx`.

## File directory

|File|Role|
|-|-|
|`config.yaml`|Fields, labels, sample values, contract types|
|`templates/`|Word templates with `{{ }}` placeholders|
|`engine.py`|Validation and generation, used by both modes|
|`app.py`|Streamlit interface|
|`make\\\_samples.py`|Rebuilds the files in `samples/`|

To add a contract type, add a template and a `contract\\\_types` entry in `config.yaml`.
A new kind of rule (beyond required, type and date order) needs a change in `engine.py`.

Tests: `.venv\\\\Scripts\\\\python.exe -m pip install pytest`, then
`.venv\\\\Scripts\\\\python.exe -m pytest`. The tests assume the current Lao samples.

## Hosting a demo

Push to GitHub and deploy `app.py` on Streamlit Community Cloud. Use invented data only.

## Possible next steps

PDF output and PDF terms of reference, logins, approval workflow, e-signature, audit log.

