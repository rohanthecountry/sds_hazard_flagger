# SDS Hazard Flagger

An AI-powered tool that reads a **Safety Data Sheet (SDS)** PDF and flags the
information a worker needs before handling a chemical:

- GHS / WHMIS 2015 hazard classifications, signal word, and pictograms
- Hazard statements (H-codes)
- Required personal protective equipment (PPE)
- Occupational exposure limits (ACGIH, OSHA, provincial OELs)
- First aid highlights
- The top concerns in plain language, plus anything missing or unclear in the SDS

Built with Python, [pdfplumber](https://github.com/jsvine/pdfplumber) for PDF
text extraction, and the [Claude API](https://docs.claude.com) for analysis.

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
4. **Print a report** in the terminal, and optionally save it with `--json`.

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

**Where to put your own SDS files:** drop them into the `samples` folder and
run `python sds_flagger.py samples\your_file.pdf`. Real SDSs are free to
download from supplier websites (for example Sigma-Aldrich, Fisher Scientific,
or the manufacturer of any chemical you use in a lab).

Each run costs a few cents of API credit for a typical 10 to 15 page SDS.

## Limitations

- Image-only PDFs work, but cost more per run than text PDFs. When you can,
  use the SDS exactly as downloaded from the supplier instead of re-printing it.
- The output is an aid for reading an SDS faster, not a replacement for it.
  Always confirm critical information against the original SDS.

## Roadmap

- [ ] Batch mode: process a whole folder of SDSs into one spreadsheet
- [ ] Compare against a site's PPE inventory and flag gaps
- [ ] Simple web interface

## License

MIT, see [LICENSE](LICENSE).
