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
    python sds_flagger.py path/to/sds.pdf
    python sds_flagger.py path/to/sds.pdf --json report.json

The Claude API key is read from the ANTHROPIC_API_KEY environment variable,
which can be stored in a local .env file (never commit that file).
"""

import argparse
import base64
import json
import os
import sys
from pathlib import Path
from typing import Literal

import anthropic
import pdfplumber
from dotenv import load_dotenv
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
its H-code, fill in the standard GHS H-code whose official text matches that \
statement (for example 'Causes severe skin burns and eye damage' is H314) and set \
code_inferred to true. Only do this when the match is exact; otherwise write \
'Not stated' as the code. Set code_inferred to false for codes printed in the SDS.
- Keep PPE and first aid items short and specific (one action per item).
- top_concerns should be plain-language warnings a new worker would understand."""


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


def analyze_sds(content: list[dict], model: str) -> SDSReport:
    """Send the SDS to Claude and return a validated SDSReport."""
    # The client reads ANTHROPIC_API_KEY from the environment automatically.
    client = anthropic.Anthropic()

    response = client.messages.parse(
        model=model,
        max_tokens=16000,
        system=SYSTEM_PROMPT,
        messages=[
            {
                "role": "user",
                "content": content,
            }
        ],
        output_format=SDSReport,
    )

    # Claude can occasionally decline a request; report that clearly.
    if response.stop_reason == "refusal":
        raise RuntimeError("Claude declined to analyze this document.")
    if response.stop_reason == "max_tokens":
        raise RuntimeError("The answer was cut off. Try a shorter SDS.")

    return response.parsed_output


# ---------------------------------------------------------------------------
# 4. Print a readable report in the terminal
# ---------------------------------------------------------------------------


def print_section(title: str, items: list[str]) -> None:
    print(f"\n{title}")
    print("-" * len(title))
    if not items:
        print("  (none found)")
    for item in items:
        print(f"  - {item}")


def filter_limits(limits: list[ExposureLimit], province: str) -> list[ExposureLimit]:
    """Keep only the chosen province's limits plus ACGIH (the reference most
    provinces base their own limits on). 'ALL' keeps everything."""
    if province == "ALL":
        return limits
    return [e for e in limits if e.jurisdiction in (province, "ACGIH")]


def print_report(report: SDSReport, province: str) -> None:
    print("=" * 60)
    print(f"SDS HAZARD REPORT: {report.product_name}")
    print("=" * 60)
    print(f"Manufacturer : {report.manufacturer}")
    print(f"CAS numbers  : {', '.join(report.cas_numbers) or 'Not stated'}")
    print(f"Signal word  : {report.signal_word}")
    print(f"Risk level   : {report.risk_level}")

    print_section("TOP CONCERNS", report.top_concerns)
    print_section(
        "GHS / WHMIS CLASSIFICATIONS",
        [f"{c.hazard_class}, {c.category}" for c in report.ghs_classifications],
    )
    print_section("PICTOGRAMS", report.pictograms)
    print_section(
        "HAZARD STATEMENTS",
        [
            f"{h.code}{' (inferred)' if h.code_inferred else ''}: {h.text}"
            for h in report.hazard_statements
        ],
    )
    if any(h.code_inferred for h in report.hazard_statements):
        print("  (inferred = this SDS left the code out; matched from the standard GHS list)")
    print_section("REQUIRED PPE", report.required_ppe)
    limits = filter_limits(report.exposure_limits, province)
    title = "EXPOSURE LIMITS"
    if province != "ALL":
        title += f" ({province} + ACGIH; use --province all to see every limit)"
    print_section(title, [f"{e.agency} {e.limit_type}: {e.value}" for e in limits])
    print_section("FIRST AID", report.first_aid)
    print_section("MISSING OR UNCLEAR IN THIS SDS", report.missing_or_unclear)
    print()


# ---------------------------------------------------------------------------
# 5. Command-line entry point
# ---------------------------------------------------------------------------


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Flag hazards, PPE, and WHMIS/GHS info from an SDS PDF."
    )
    parser.add_argument("pdf", type=Path, help="Path to the SDS PDF file")
    parser.add_argument(
        "--json", type=Path, metavar="FILE", help="Also save the report as JSON"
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

    if not os.getenv("ANTHROPIC_API_KEY"):
        print(
            "Error: ANTHROPIC_API_KEY is not set. Add it to a .env file "
            "(see README, step 5).",
            file=sys.stderr,
        )
        return 1

    if not args.pdf.is_file():
        print(f"Error: file not found: {args.pdf}", file=sys.stderr)
        return 1

    print(f"Reading {args.pdf.name} ...")
    content, method = build_message_content(args.pdf)
    print(f"Input: {method}")

    model = os.getenv("SDS_MODEL", DEFAULT_MODEL)
    print(f"Analyzing with {model} (this can take up to a minute) ...")
    try:
        report = analyze_sds(content, model)
    except anthropic.AuthenticationError:
        print(
            "Error: the API key was rejected. Check ANTHROPIC_API_KEY in your .env file.",
            file=sys.stderr,
        )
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

    print_report(report, args.province)

    if args.json:
        args.json.write_text(json.dumps(report.model_dump(), indent=2))
        print(f"Saved JSON report to {args.json}")

    return 0


if __name__ == "__main__":
    sys.exit(main())
