"""
SDS Hazard Flagger
==================

Reads a Safety Data Sheet (SDS) PDF and uses Claude to pull out the
information a worker needs before handling the chemical:

  * GHS / WHMIS hazard classifications and signal word
  * Hazard statements (H-codes)
  * Required personal protective equipment (PPE)
  * Occupational exposure limits
  * First aid highlights

Usage:
    python sds_flagger.py path/to/sds.pdf                 (one file)
    python sds_flagger.py path/to/sds.pdf --json out.json
    python sds_flagger.py path/to/folder                  (batch: every PDF)

The Claude API key is read from the ANTHROPIC_API_KEY environment variable,
which can be stored in a local .env file (never commit that file).
"""

import argparse
import base64
import math
import json
import os
import sys
import time
from pathlib import Path
from typing import Literal

import anthropic
import pdfplumber
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from pydantic import BaseModel, Field

# Model used for the analysis. Override it without editing code by setting
# SDS_MODEL in your .env file (for example SDS_MODEL=claude-sonnet-5-5).
DEFAULT_MODEL = "claude-opus-5-5"


# ---------------------------------------------------------------------------
# 1. The shape of the answer we want back from Claude
# ---------------------------------------------------------------------------
# Pydantic models describe the exact JSON structure we expect. The Anthropic
# SDK sends this schema to Claude and checks the reply against it, so we
# always get clean, predictable data instead of free-form text.


class HazardClassification(BaseModel):
    hazard_class: str = Field(description="e.g. 'Flammable liquids'")
    category: str = Field(description="e.g. 'Category 2'")


class HazardStatement(BaseModel):
    code: str = Field(description="H-code such as 'H225'")
    text: str = Field(description="Full statement text")
    code_inferred: bool = Field(
        description="True if the SDS did not print this H-code and it was "
        "matched from the standard GHS list using the statement text"
    )


# Canadian province/territory codes, plus the main non-provincial sources
# of exposure limits. Used by the --province option to filter the report.
PROVINCES = ["AB", "BC", "MB", "NB", "NL", "NS", "NT", "NU", "ON", "PE", "QC", "SK", "YT"]
Jurisdiction = Literal[
    "AB", "BC", "MB", "NB", "NL", "NS", "NT", "NU", "ON", "PE", "QC", "SK", "YT",
    "ACGIH", "OSHA", "NIOSH", "OTHER",
]


class ExposureLimit(BaseModel):
    jurisdiction: Jurisdiction = Field(
        description="Two-letter province/territory code for Canadian limits, "
        "otherwise ACGIH, OSHA, NIOSH, or OTHER"
    )
    agency: str = Field(description="e.g. 'ACGIH TLV', 'OSHA PEL', 'Alberta OEL'")
    limit_type: str = Field(description="e.g. 'TWA 8h', 'STEL', 'Ceiling'")
    value: str = Field(description="Value with units, e.g. '200 ppm'")


class SDSReport(BaseModel):
    is_sds: bool = Field(
        description="False if the document is not a Safety Data Sheet at all"
    )
    product_name: str
    manufacturer: str
    cas_numbers: list[str]
    signal_word: str = Field(description="'Danger', 'Warning', or 'None'")
    ghs_classifications: list[HazardClassification]
    pictograms: list[str] = Field(description="e.g. 'Flame', 'Skull and crossbones'")
    hazard_statements: list[HazardStatement]
    required_ppe: list[str] = Field(description="Specific PPE, e.g. 'Nitrile gloves'")
    exposure_limits: list[ExposureLimit]
    first_aid: list[str] = Field(description="Short first aid actions by exposure route")
    top_concerns: list[str] = Field(
        description="The 3 to 5 most important things a worker must know"
    )
    risk_level: str = Field(description="'High', 'Medium', or 'Low' overall")
    missing_or_unclear: list[str] = Field(
        description="Sections that were missing, blank, or unclear in the SDS"
    )


# ---------------------------------------------------------------------------
# 2. Read the text out of the PDF
# ---------------------------------------------------------------------------


def extract_pdf_text(pdf_path: Path) -> str:
    """Return all the text in the PDF, with a page marker before each page."""
    pages = []
    with pdfplumber.open(pdf_path) as pdf:
        for number, page in enumerate(pdf.pages, start=1):
            text = page.extract_text() or ""
            pages.append(f"--- Page {number} ---\n{text}")
    return "\n\n".join(pages)


# ---------------------------------------------------------------------------
# 3. Ask Claude to analyze the text
# ---------------------------------------------------------------------------

SYSTEM_PROMPT = """You are an occupational health and safety specialist who reads \
Safety Data Sheets (SDS) for chemical plant workers in Canada.

Extract the hazard information from the SDS text you are given. Follow these rules:
- Use only information that appears in the SDS. Do not guess or add facts from \
outside knowledge. If something is not stated, leave the list empty or write \
'Not stated', and record it under missing_or_unclear.
- Use the GHS / WHMIS 2015 wording that the SDS uses for classes, categories, \
and hazard statements.
- One exception to the first rule: if the SDS prints a hazard statement without \
its H-code, fill in the standard GHS H-code whose official statement means the \
same thing and set code_inferred to true. Small wording differences still count \
as a match: 'and' vs 'or', US vs UK spelling, singular vs plural. For example \
'May cause drowsiness and dizziness' is H336 and 'Highly flammable liquid and \
vapor' is H225. Some statements have no GHS H-code at all, such as WHMIS \
'Health hazards not otherwise classified' (e.g. 'Repeated exposure may cause \
skin dryness or cracking'); for those write 'No H-code' as the code and set \
code_inferred to false. Set code_inferred to false for codes printed in the SDS.
- Keep PPE and first aid items short and specific (one action per item).
- top_concerns should be plain-language warnings a new worker would understand.
- Always write the report in English, even if the SDS is in French or another \
language.
- If the document is not a Safety Data Sheet, set is_sds to false, write \
'Not an SDS' as the product name, and leave every list empty."""


# If a PDF has less readable text than this, we treat it as a scanned image.
MIN_TEXT_CHARS = 200


def build_message_content(pdf_path: Path) -> tuple[list[dict], str]:
    """Decide how to send the SDS to Claude.

    Most SDS PDFs contain real text, so we send just the text (cheaper and
    faster). Some PDFs are only pictures of pages, for example scanned
    sheets or files made with "Microsoft Print to PDF". For those we send
    the PDF file itself, and Claude reads the page images directly.

    Returns the message content and a short note describing the method used.
    """
    sds_text = extract_pdf_text(pdf_path)
    real_text = sds_text.replace("--- Page", "")
    if len(real_text.strip()) >= MIN_TEXT_CHARS:
        content = [
            {"type": "text", "text": f"Here is the SDS text:\n\n<sds>\n{sds_text}\n</sds>"}
        ]
        return content, "text extracted from the PDF"

    pdf_data = base64.standard_b64encode(pdf_path.read_bytes()).decode("utf-8")
    content = [
        {
            "type": "document",
            "source": {
                "type": "base64",
                "media_type": "application/pdf",
                "data": pdf_data,
            },
        },
        {"type": "text", "text": "Here is the SDS as a PDF document."},
    ]
    return content, "PDF sent as page images (no text layer found)"


# The API accepts requests up to 32 MB; base64 makes a PDF about 1/3 bigger.
MAX_PDF_BYTES = 22 * 1024 * 1024


def make_client() -> anthropic.Anthropic:
    """Create the Claude API client.

    It reads ANTHROPIC_API_KEY from the environment. max_retries tells the SDK
    to automatically wait and retry when the API is busy (rate limits,
    temporary server errors, dropped connections) before giving up.
    """
    return anthropic.Anthropic(max_retries=4)


def analyze_sds(
    client: anthropic.Anthropic, content: list[dict], model: str
) -> tuple[SDSReport, int, int]:
    """Send the SDS to Claude.

    Returns the validated report plus the input and output token counts,
    which is what the API bills for.
    """
    response = client.messages.parse(
        model=model,
        max_tokens=16000,
        system=SYSTEM_PROMPT,
        messages=[{"role": "user", "content": content}],
        output_format=SDSReport,
    )

    # Claude can occasionally decline a request; report that clearly.
    if response.stop_reason == "refusal":
        raise RuntimeError("Claude declined to analyze this document.")
    if response.stop_reason == "max_tokens":
        raise RuntimeError("The answer was cut off before it finished.")
    if response.parsed_output is None:
        raise RuntimeError("Claude's answer did not match the report format.")

    usage = response.usage
    return response.parsed_output, usage.input_tokens, usage.output_tokens


def process_pdf(
    client: anthropic.Anthropic, pdf_path: Path, model: str
) -> tuple[SDSReport, str, int, int]:
    """Read one PDF and analyze it. Returns (report, method, tokens in, tokens out)."""
    size = pdf_path.stat().st_size
    if size == 0:
        raise RuntimeError("The file is empty (0 bytes).")
    if size > MAX_PDF_BYTES:
        raise RuntimeError("PDF is larger than 22 MB, too big to send to the API.")
    try:
        content, method = build_message_content(pdf_path)
    except Exception as error:  # pdfplumber raises many kinds of errors
        raise RuntimeError(
            "Could not open the PDF. The file may be damaged or not a real PDF."
        ) from error
    report, tokens_in, tokens_out = analyze_sds(client, content, model)
    if not report.is_sds:
        raise RuntimeError("This PDF doesn't look like a Safety Data Sheet.")
    return report, method, tokens_in, tokens_out


# ---------------------------------------------------------------------------
# 4. Format a readable report
# ---------------------------------------------------------------------------


def hazard_code_label(h: HazardStatement) -> str:
    """'H314', 'H314 (inferred)', or '(no H-code)' for statements without one."""
    if not h.code.strip().upper().startswith(("H", "EUH")):
        return "(no H-code)"
    return f"{h.code} (inferred)" if h.code_inferred else h.code


def limits_or_reason(limits: list[ExposureLimit], province: str) -> list[str]:
    """Exposure limits to show, or a short note explaining why there are none,
    so an empty result never looks like lost data."""
    shown = filter_limits(limits, province)
    if shown:
        return [f"{e.agency} {e.limit_type}: {e.value}" for e in shown]
    if not limits:
        return ["None listed in this SDS"]
    return [
        f"None listed for {province} or ACGIH "
        f"({len(limits)} other limit(s) in the full report; try --province all)"
    ]


def format_section(title: str, items: list[str]) -> list[str]:
    lines = ["", title, "-" * len(title)]
    if not items:
        lines.append("  (none found)")
    lines.extend(f"  - {item}" for item in items)
    return lines


def filter_limits(limits: list[ExposureLimit], province: str) -> list[ExposureLimit]:
    """Keep only the chosen province's limits plus ACGIH (the reference most
    provinces base their own limits on). 'ALL' keeps everything."""
    if province == "ALL":
        return limits
    return [e for e in limits if e.jurisdiction in (province, "ACGIH")]


def format_report(report: SDSReport, province: str) -> str:
    """Build the full text report, used for the terminal and for .txt files."""
    lines = [
        "=" * 60,
        f"SDS HAZARD REPORT: {report.product_name}",
        "=" * 60,
        f"Manufacturer : {report.manufacturer}",
        f"CAS numbers  : {', '.join(report.cas_numbers) or 'Not stated'}",
        f"Signal word  : {report.signal_word}",
        f"Risk level   : {report.risk_level}",
    ]
    lines += format_section("TOP CONCERNS", report.top_concerns)
    lines += format_section(
        "GHS / WHMIS CLASSIFICATIONS",
        [f"{c.hazard_class}, {c.category}" for c in report.ghs_classifications],
    )
    lines += format_section("PICTOGRAMS", report.pictograms)
    lines += format_section(
        "HAZARD STATEMENTS",
        [f"{hazard_code_label(h)}: {h.text}" for h in report.hazard_statements],
    )
    if any(h.code_inferred for h in report.hazard_statements):
        lines.append("  (inferred = this SDS left the code out; matched from the standard GHS list)")
    lines += format_section("REQUIRED PPE", report.required_ppe)
    title = "EXPOSURE LIMITS"
    if province != "ALL":
        title += f" ({province} + ACGIH; use --province all to see every limit)"
    lines += format_section(title, limits_or_reason(report.exposure_limits, province))
    lines += format_section("FIRST AID", report.first_aid)
    lines += format_section("MISSING OR UNCLEAR IN THIS SDS", report.missing_or_unclear)
    lines.append("")
    return "\n".join(lines)


# ---------------------------------------------------------------------------
# 5. Batch mode: a whole folder of SDSs -> per-file reports + summary.xlsx
# ---------------------------------------------------------------------------

RISK_ORDER = {"high": 0, "medium": 1, "low": 2}


def count_category_1(report: SDSReport) -> int:
    """How many hazards are in the most severe category (1, 1A, 1B, ...)."""
    return sum(
        1 for c in report.ghs_classifications
        if c.category.replace(" ", "").lower().startswith("category1")
    )


def risk_sort_key(report: SDSReport) -> tuple:
    """Sort order for the summary: High before Medium before Low, then
    'Danger' before 'Warning', then more severe (Category 1) hazards first,
    then more hazard statements first."""
    return (
        RISK_ORDER.get(report.risk_level.strip().lower(), 3),
        0 if report.signal_word.strip().lower() == "danger" else 1,
        -count_category_1(report),
        -len(report.hazard_statements),
    )


def load_cached_report(json_path: Path, pdf_path: Path) -> SDSReport | None:
    """Reuse an earlier report if it is newer than the PDF, so re-running a
    batch doesn't pay to analyze the same file twice."""
    if not json_path.is_file() or json_path.stat().st_mtime < pdf_path.stat().st_mtime:
        return None
    try:
        return SDSReport.model_validate_json(json_path.read_text(encoding="utf-8"))
    except ValueError:
        return None  # Old or damaged file: just analyze the PDF again.


# Summary spreadsheet layout: (column title, width in characters).
SUMMARY_COLUMNS = [
    ("Rank", 6), ("File", 26), ("Product", 26), ("CAS numbers", 14),
    ("Signal word", 9), ("Risk level", 9), ("Category 1 hazards", 10),
    ("Hazard codes", 16), ("Pictograms", 20), ("Required PPE", 60),
    ("Exposure limits", 40), ("Top concerns", 60), ("Status", 22),
]
RISK_FILLS = {
    "high": PatternFill("solid", fgColor="F8CBAD"),
    "medium": PatternFill("solid", fgColor="FFE699"),
    "low": PatternFill("solid", fgColor="C6E0B4"),
}


def summary_row(rank, file: str, rep: SDSReport | None, status: str, province: str) -> list:
    """One spreadsheet row. List fields put one item per line inside the cell."""
    if rep is None:
        return ["", file] + [""] * (len(SUMMARY_COLUMNS) - 3) + [status]
    return [
        rank,
        file,
        rep.product_name,
        "\n".join(rep.cas_numbers),
        rep.signal_word,
        rep.risk_level,
        count_category_1(rep),
        "\n".join(hazard_code_label(h) for h in rep.hazard_statements),
        "\n".join(rep.pictograms),
        "\n".join(f"• {item}" for item in rep.required_ppe),
        "\n".join(limits_or_reason(rep.exposure_limits, province)),
        "\n".join(f"• {item}" for item in rep.top_concerns),
        status,
    ]


def lines_needed(text: str, width: int) -> int:
    """Estimate how many lines a wrapped cell needs, to set the row height
    (Excel doesn't resize rows by itself for files made by Python)."""
    return sum(max(1, math.ceil(len(line) / (width * 1.1))) for line in str(text).split("\n"))


def write_summary_xlsx(path: Path, results: list[dict], province: str) -> None:
    """Write summary.xlsx: one row per SDS, ranked from highest to lowest risk,
    with wrapped text, set column widths, and the risk level colour-coded."""
    ok = sorted((r for r in results if r["report"]), key=lambda r: risk_sort_key(r["report"]))
    failed = [r for r in results if not r["report"]]

    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"

    headers = [name for name, _ in SUMMARY_COLUMNS]
    limits_title = f"Exposure limits ({province}{' + ACGIH' if province != 'ALL' else ''})"
    headers[headers.index("Exposure limits")] = limits_title
    ws.append(headers)
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="305496")
        cell.alignment = Alignment(wrap_text=True, vertical="center")

    rows = [summary_row(rank, r["file"], r["report"], r["status"], province)
            for rank, r in enumerate(ok, start=1)]
    rows += [summary_row("", r["file"], None, r["status"], province) for r in failed]

    for row in rows:
        ws.append(row)
        row_number = ws.max_row
        height_lines = 1
        for col, (value, (_, width)) in enumerate(zip(row, SUMMARY_COLUMNS), start=1):
            cell = ws.cell(row=row_number, column=col)
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            height_lines = max(height_lines, lines_needed(value, width))
        ws.row_dimensions[row_number].height = 15 * height_lines
        risk = str(row[5]).strip().lower()
        if risk in RISK_FILLS:
            ws.cell(row=row_number, column=6).fill = RISK_FILLS[risk]

    for col, (_, width) in enumerate(SUMMARY_COLUMNS, start=1):
        ws.column_dimensions[get_column_letter(col)].width = width
    ws.row_dimensions[1].height = 32
    ws.freeze_panes = "D2"  # Keep the header row and Rank/File/Product visible.
    ws.auto_filter.ref = ws.dimensions
    # Printing: landscape, everything squeezed to one page wide.
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True

    note_row = ws.max_row + 2
    ws.cell(row=note_row, column=2, value=(
        "(inferred) = the SDS printed the statement without its code; matched "
        "from the standard GHS list. Full details for each chemical are in its "
        ".txt report in this folder."
    ))
    wb.save(path)


def run_batch(
    folder: Path, out_dir: Path, province: str, model: str, force: bool, summary_only: bool
) -> int:
    pdfs = sorted(p for p in folder.iterdir() if p.suffix.lower() == ".pdf")
    if not pdfs:
        print(f"No PDF files found in {folder}", file=sys.stderr)
        return 1

    out_dir.mkdir(parents=True, exist_ok=True)
    client = None if summary_only else make_client()
    if summary_only:
        print("Rebuilding the summary from saved reports only (no API calls).")
    else:
        print(f"Found {len(pdfs)} PDF(s) in {folder}. Using {model}.")
    print(f"Reports will be saved in {out_dir}{os.sep}\n")

    results = []
    total_in = total_out = 0
    for number, pdf in enumerate(pdfs, start=1):
        prefix = f"[{number}/{len(pdfs)}] {pdf.name}"
        json_path = out_dir / f"{pdf.stem}.json"

        cached = None if force else load_cached_report(json_path, pdf)
        if cached:
            print(f"{prefix}: already done, reusing saved report (no API cost)")
            results.append({"file": pdf.name, "report": cached, "status": "OK (saved report)"})
            continue

        if summary_only:
            print(f"{prefix}: no saved report, skipped")
            results.append({"file": pdf.name, "report": None, "status": "SKIPPED: no saved report"})
            continue

        print(f"{prefix}: analyzing ...", end=" ", flush=True)
        start = time.time()
        try:
            report, method, tokens_in, tokens_out = process_pdf(client, pdf, model)
        except anthropic.AuthenticationError:
            print("\nError: the API key was rejected. Check ANTHROPIC_API_KEY in .env.", file=sys.stderr)
            return 1  # Every other file would fail the same way, so stop here.
        except (anthropic.APIError, RuntimeError) as error:
            message = getattr(error, "message", None) or str(error)
            print(f"FAILED: {message}")
            results.append({"file": pdf.name, "report": None, "status": f"FAILED: {message}"})
            continue

        total_in += tokens_in
        total_out += tokens_out
        json_path.write_text(json.dumps(report.model_dump(), indent=2), encoding="utf-8")
        (out_dir / f"{pdf.stem}.txt").write_text(format_report(report, province), encoding="utf-8")
        note = " (read as page images)" if "images" in method else ""
        print(
            f"done in {time.time() - start:.0f}s, risk {report.risk_level}{note}, "
            f"{tokens_in:,} tokens in / {tokens_out:,} out"
        )
        results.append({"file": pdf.name, "report": report, "status": "OK"})

    summary_path = out_dir / "summary.xlsx"
    try:
        write_summary_xlsx(summary_path, results, province)
    except PermissionError:
        print(f"\nError: can't write {summary_path}. Close it in Excel and run again.", file=sys.stderr)
        return 1

    # Short ranked table in the terminal.
    ranked = sorted((r for r in results if r["report"]), key=lambda r: risk_sort_key(r["report"]))
    failed = [r for r in results if not r["report"]]
    print("\nRANKED BY RISK")
    print("--------------")
    for rank, r in enumerate(ranked, start=1):
        rep = r["report"]
        print(f"  {rank}. {rep.product_name}  [{rep.risk_level}, {rep.signal_word}]  ({r['file']})")
    for r in failed:
        print(f"  -  {r['file']}: {r['status']}")

    print(f"\n{len(ranked)} succeeded, {len(failed)} failed.")
    if total_in:
        print(f"Tokens used this run: {total_in:,} in / {total_out:,} out.")
    print(f"Summary spreadsheet: {summary_path}")
    return 0 if not failed else 2


# ---------------------------------------------------------------------------
# 6. Single-file mode
# ---------------------------------------------------------------------------


def run_single(pdf: Path, json_out: Path | None, province: str, model: str) -> int:
    print(f"Reading {pdf.name} and analyzing with {model} (this can take up to a minute) ...")
    try:
        report, method, tokens_in, tokens_out = process_pdf(make_client(), pdf, model)
    except anthropic.AuthenticationError:
        print("Error: the API key was rejected. Check ANTHROPIC_API_KEY in .env.", file=sys.stderr)
        return 1
    except anthropic.APIConnectionError:
        print("Error: could not reach the Claude API. Check your internet.", file=sys.stderr)
        return 1
    except anthropic.APIStatusError as error:
        print(f"Error from the Claude API ({error.status_code}): {error.message}", file=sys.stderr)
        return 1
    except RuntimeError as error:
        print(f"Error: {error}", file=sys.stderr)
        return 1

    print(f"Input: {method}. Tokens: {tokens_in:,} in / {tokens_out:,} out.\n")
    print(format_report(report, province))
    if json_out:
        json_out.write_text(json.dumps(report.model_dump(), indent=2), encoding="utf-8")
        print(f"Saved JSON report to {json_out}")
    return 0


# ---------------------------------------------------------------------------
# 7. Command-line entry point
# ---------------------------------------------------------------------------


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Flag hazards, PPE, and WHMIS/GHS info from SDS PDFs."
    )
    parser.add_argument(
        "path", type=Path, help="An SDS PDF file, or a folder of them (batch mode)"
    )
    parser.add_argument(
        "--json", type=Path, metavar="FILE",
        help="Single-file mode: also save the report as JSON",
    )
    parser.add_argument(
        "--out", type=Path, default=Path("reports"), metavar="FOLDER",
        help="Batch mode: where to save reports and summary.xlsx (default: reports)",
    )
    parser.add_argument(
        "--force", action="store_true",
        help="Batch mode: re-analyze files that already have a saved report",
    )
    parser.add_argument(
        "--summary-only", action="store_true",
        help="Batch mode: rebuild summary.xlsx from saved reports, with no API calls",
    )
    parser.add_argument(
        "--province",
        default="AB",
        type=str.upper,
        choices=PROVINCES + ["ALL"],
        help="Show exposure limits for this province or territory plus ACGIH "
        "(default: AB). Use 'all' to show every limit in the SDS.",
    )
    args = parser.parse_args()

    load_dotenv()  # Loads ANTHROPIC_API_KEY (and optional SDS_MODEL) from .env

    if not os.getenv("ANTHROPIC_API_KEY") and not args.summary_only:
        print(
            "Error: ANTHROPIC_API_KEY is not set. Add it to a .env file "
            "(see README, step 5).",
            file=sys.stderr,
        )
        return 1

    model = os.getenv("SDS_MODEL", DEFAULT_MODEL)
    if args.path.is_dir():
        return run_batch(args.path, args.out, args.province, model, args.force, args.summary_only)
    if args.path.is_file():
        return run_single(args.path, args.json, args.province, model)

    print(f"Error: not found: {args.path}", file=sys.stderr)
    return 1


if __name__ == "__main__":
    sys.exit(main())
