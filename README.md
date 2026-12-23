# SDS Hazard Flagger

**Turns a folder of Safety Data Sheets into a ranked hazard summary that a
safety team can act on.**

A Python tool that uses the Claude API to read chemical Safety Data Sheets
(SDSs), pull out the WHMIS / GHS hazards, PPE, exposure limits and first aid,
and rank every chemical from highest to lowest risk in one Excel sheet.

<!-- SCREENSHOT: add an image of reports/summary.xlsx here, e.g.
![Ranked summary of 11 SDSs in Excel](docs/summary.png)
-->

## The problem

Every chemical on a Canadian worksite comes with an SDS: a 10+ page document
in a standard 16-section format. The information a worker needs first (how
dangerous is it, what do I wear, what are the limits, what do I do if
exposed) is spread across several sections, and the layout and wording vary
from supplier to supplier. Reviewing a site's full chemical inventory means
reading every one of these documents by hand.

## What it does

- **Batch mode:** point it at a folder of SDS PDFs and get `summary.xlsx`,
  with one row per chemical ranked by risk, plus a full report for each SDS.
- **WHMIS 2015 / GHS aware:** hazard classes and categories, signal word,
  pictograms and H-codes. H-codes the SDS leaves out are filled in from the
  standard GHS list and marked "(inferred)".
- **Province-specific exposure limits:** shows Alberta's legal limits plus
  ACGIH by default, or any other province with `--province`.
- **Flags gaps in the SDS itself**, such as blank sections or two sections
  that contradict each other.
- **Handles real-world files:** scanned or image-only PDFs, French-language
  SDSs, and damaged or non-SDS files, which are reported without stopping the
  batch.
- **Cost-aware:** reports are cached so re-runs only pay for new files, and
  token usage is printed for each run.

## Why I built this

<!-- DRAFT: rewrite this in your own words. -->
I'm a second-year chemical engineering student at the University of Calgary.
In labs and on worksites, SDSs are the first line of chemical safety, but
they're long and inconsistent, and the key details are easy to miss. I wanted
to see how far AI could go at taking the slow, manual part of that review off
a safety team's plate, inside the workflow they already use, while keeping a
person in charge of the final call.

## Tech

Python, the [Claude API](https://docs.claude.com) with structured outputs
(Pydantic schema), [pdfplumber](https://github.com/jsvine/pdfplumber) for
PDF text, and openpyxl for the Excel summary.

## Example

```
> python sds_flagger.py samples/sample_acetone_sds.pdf

============================================================
SDS HAZARD REPORT: Acetone
============================================================
Signal word  : Danger
Risk level   : High

TOP CONCERNS
------------
  - Highly flammable: keep away from sparks, flames, and hot surfaces
  ...
REQUIRED PPE
------------
  - Chemical splash goggles
  - Butyl rubber gloves
  ...
```

## How it works

1. **Read the PDF.** `pdfplumber` pulls the text out of every page. If the PDF
   has no text layer (a scanned sheet, or a file saved with "Microsoft Print to
   PDF"), the PDF itself is sent instead and Claude reads the page images.
2. **Ask Claude.** The SDS is sent to Claude with instructions to act as an
   occupational health and safety specialist and to use only what the SDS says.
3. **Get structured data back.** The answer must match a fixed schema
   (defined with Pydantic in `sds_flagger.py`), so every report has the same
   fields and can be saved as JSON for spreadsheets or other tools.
4. **Report.** A single file prints to the terminal. A folder produces a
   report per SDS plus `summary.xlsx`, ranked by risk.

## Setup on Windows (step by step)

You only need to do steps 1 to 5 once.

### 1. Install the tools

- **Python 3.10 or newer**: download from [python.org](https://www.python.org/downloads/).
  In the installer, tick **"Add python.exe to PATH"**.
- **Git**: download from [git-scm.com](https://git-scm.com/download/win) and accept the defaults.
- **VS Code**: download from [code.visualstudio.com](https://code.visualstudio.com/),
  then install the **Python** extension (Extensions icon on the left, search "Python").

### 2. Download this project

Open **VS Code**, then open a terminal with **Terminal > New Terminal** and run:

```powershell
cd $HOME\Documents
git clone https://github.com/rohanthecountry/sds_hazard_flagger.git
cd sds_hazard_flagger
code .
```

### 3. Create a virtual environment

A virtual environment ("venv") keeps this project's packages separate from
everything else on your computer.

```powershell
python -m venv .venv
.venv\Scripts\Activate.ps1
```

You should now see `(.venv)` at the start of the terminal line. If PowerShell
says scripts are disabled, run this once and try again:

```powershell
Set-ExecutionPolicy -Scope CurrentUser RemoteSigned
```

When VS Code asks "We noticed a new environment, select it?", click **Yes**.

### 4. Install the packages

```powershell
pip install -r requirements.txt
```

### 5. Add your Claude API key

1. Sign in at [platform.claude.com](https://platform.claude.com), add a small
   amount of credit under **Billing**, and create a key under **API Keys**.
2. Copy the example settings file:

   ```powershell
   copy .env.example .env
   ```

3. Open `.env` in VS Code and replace `sk-ant-your-key-here` with your key.

`.env` is in `.gitignore`, so your key never gets uploaded to GitHub.
Never paste the key directly into `sds_flagger.py`.

## Usage

Each time you open a new terminal, activate the venv first:

```powershell
.venv\Scripts\Activate.ps1
```

Then run the tool on any SDS PDF:

```powershell
python sds_flagger.py samples\sample_acetone_sds.pdf
python sds_flagger.py "C:\path\to\your\sds.pdf" --json report.json
```

Exposure limits are shown for Alberta plus ACGIH by default. To pick another
province or territory, or to see every limit in the SDS:

```powershell
python sds_flagger.py samples\sample_acetone_sds.pdf --province ON
python sds_flagger.py samples\sample_acetone_sds.pdf --province all
```

### Batch mode: a whole folder at once

Give the tool a folder instead of a file and it analyzes every PDF inside:

```powershell
python sds_flagger.py samples\batch_test
```

It shows progress as it goes, then saves everything to a `reports` folder:

- `summary.xlsx`: one row per chemical, **ranked from highest to lowest
  risk**, with the risk level colour-coded. Long cells (PPE, exposure limits,
  top concerns) list one item per line and wrap, so nothing is cut off. The
  header row and the Rank/File/Product columns stay visible as you scroll.
- `<file name>.txt` and `<file name>.json`: the full report for each SDS.

Batch mode is built to keep going when something goes wrong:

- **One bad file doesn't stop the batch.** Damaged files, empty files, and
  PDFs that aren't SDSs are listed as FAILED with the reason, and the rest
  still run.
- **Busy API?** It waits and retries automatically, up to 4 times.
- **Re-running is cheap.** Files that already have a report in `reports` are
  skipped (no API cost), so after a failure you can just run the same command
  again. Add `--force` to re-analyze everything, or `--out other_folder` to
  save somewhere else.
- **Rebuild the spreadsheet for free.** `--summary-only` remakes
  `summary.xlsx` from the saved reports without calling the API at all.
  To re-analyze one file, delete its `.json` in `reports` and run the batch
  again.

`samples\batch_test` comes with three bad files (`broken.pdf`, `empty.pdf`,
`not_an_sds.pdf`) for testing that the tool handles them. Add real SDSs
to the same folder.

**Where to put your own SDS files:** drop them into the `samples` folder and
run `python sds_flagger.py samples\your_file.pdf`. Real SDSs are free to
download from supplier websites (for example Sigma-Aldrich, Fisher Scientific,
or the manufacturer of any chemical you use in a lab).

Each SDS costs a few cents of API credit (more for image-only PDFs). The tool
prints the tokens used, which is what the API bills for.

## Reading the report

A plain-language guide to each part of the report.

**Signal word.** A one-word alarm level printed on the label. **Danger** is
used for the more severe hazards, **Warning** for the less severe ones.

**Risk level.** The tool's own overall rating (High, Medium, or Low), based on
the hazards found. It is a summary to help you prioritize. It is not an
official classification.

**GHS / WHMIS classifications.** GHS (Globally Harmonized System) is the UN
system for classifying chemical hazards. WHMIS 2015 is Canada's version of it,
required in every Canadian workplace. Each hazard has a **class** (the type of
hazard, like "Flammable liquids") and a **category** (how severe it is).
**Category 1 is the most severe**, and higher numbers are less severe. Letters
like 1A and 1B split a category further, with 1A the most severe.

**Pictograms.** The red-diamond symbols on the label. For example, Flame means
it can catch fire, Corrosion means it burns skin or eats metal, and Exclamation
mark means it is an irritant or has milder health effects.

**Hazard statements (H-codes).** Standard sentences that describe each hazard,
with a code number. H2xx codes are physical hazards like fire or explosion,
H3xx are health hazards, and H4xx are environmental hazards. For example,
H225 is "Highly flammable liquid and vapour" and H314 is "Causes severe skin
burns and eye damage". Some SDSs print only the sentence. When that happens,
the tool fills in the matching standard code and marks it **(inferred)**. A few
statements have no GHS code at all, like WHMIS "health hazards not otherwise
classified" (for example "Repeated exposure may cause skin dryness or
cracking" on acetone); those show as **(no H-code)**.

**Required PPE.** Personal protective equipment, the gear you wear: goggles,
gloves, lab coat, respirator. Glove material matters, because a nitrile glove
that is fine for one chemical can let another one soak through.

**Exposure limits.** The highest concentration in the air that a worker can
safely breathe. Each one has a type:

- **TWA (time-weighted average):** the average over an 8-hour shift.
- **STEL (short-term exposure limit):** the average over any 15 minutes.
- **Ceiling:** a level that must never be exceeded, even for a moment.

Limits are given in ppm (parts per million, for vapours) or mg/m³ (milligrams
per cubic metre of air, for mists and dusts). **ACGIH** is a US scientific body
whose limits (called TLVs) most provinces adopt or build on. In Canada, the
limit that is legally binding is your own province's, which is why the report
shows your province plus ACGIH. OSHA and NIOSH are US agencies.

**First aid.** What to do right away after contact, broken down by how the
chemical got in: eyes, skin, inhalation (breathing it in), or ingestion
(swallowing it).

**Missing or unclear.** Gaps or contradictions the tool found in the SDS
itself, such as blank sections or two sections that disagree. Catching these
is useful, because SDS quality varies a lot between suppliers.

## Limitations

- Image-only PDFs work, but cost more per run than text PDFs. When you can,
  use the SDS exactly as downloaded from the supplier instead of re-printing it.
- The output is an aid for reading an SDS faster, not a replacement for it.
  Always confirm critical information against the original SDS.

## Roadmap

- [x] Batch mode: process a whole folder of SDSs into one spreadsheet
- [ ] Compare against a site's PPE inventory and flag gaps
- [ ] Simple web interface

## License

MIT, see [LICENSE](LICENSE).
