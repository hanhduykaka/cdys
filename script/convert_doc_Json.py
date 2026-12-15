"""Convert quiz Word documents in a folder to the app's question JSON format.

Usage:
    python convert_doc_Json.py
    python convert_doc_Json.py --input "XSTK 150.docx"
    python convert_doc_Json.py --input-dir ./data --output-dir ./json --force

The legacy .doc format is converted to .docx with Microsoft Word or LibreOffice.
Install dependencies with: python -m pip install python-docx
"""

from __future__ import annotations

import argparse
import base64
import json
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Iterable

from docx import Document


QUESTION = re.compile(r"^(?:Câu\s*)?(\d+)\s*[.:)]\s*(.+)$", re.IGNORECASE)
OPTION = re.compile(r"^([ABCD])\s*[.)]\s*(.*)$", re.IGNORECASE)
ANSWER = re.compile(r"^(?:→\s*)?ĐÁP ÁN ĐÚNG\s*:\s*([ABCD])\b", re.IGNORECASE)
EXPLANATION = re.compile(
    r"^(?:(?:LỜI\s+)?GIẢI THÍCH|EXPLANATION)\s*:\s*(.*)$", re.IGNORECASE
)
ANSWER_KEY = re.compile(r"^\s*(\d+)\s*[.):\-]?\s*([ABCD])\s*$", re.IGNORECASE)


def find_libreoffice() -> str | None:
    for executable in ("soffice", "libreoffice"):
        found = shutil.which(executable)
        if found:
            return found

    if sys.platform == "win32":
        roots = [
            Path(r"C:\Program Files\LibreOffice\program\soffice.exe"),
            Path(r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"),
        ]
        for path in roots:
            if path.is_file():
                return str(path)
    return None


def convert_legacy_doc_with_word(source: Path, destination: Path) -> None:
    if sys.platform != "win32":
        raise RuntimeError("Microsoft Word automation is only available on Windows.")

    powershell = shutil.which("powershell.exe") or shutil.which("powershell")
    if not powershell:
        raise RuntimeError("Windows PowerShell was not found.")

    def ps_encoded_path(path: Path) -> str:
        encoded = base64.b64encode(str(path.resolve()).encode("utf-8")).decode("ascii")
        return (
            "[Text.Encoding]::UTF8.GetString("
            f"[Convert]::FromBase64String('{encoded}'))"
        )

    command = f"""
$ErrorActionPreference = 'Stop'
$inputFile = {ps_encoded_path(source)}
$outputFile = {ps_encoded_path(destination)}
$word = $null
$doc = $null
try {{
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $doc = $word.Documents.Open($inputFile, $false, $true)
    $doc.SaveAs2($outputFile, 16)
    $doc.Close(0)
    $doc = $null
}}
finally {{
    if ($null -ne $doc) {{ $doc.Close(0) }}
    if ($null -ne $word) {{ $word.Quit() }}
}}
"""
    encoded_command = base64.b64encode(command.encode("utf-16le")).decode("ascii")
    result = subprocess.run(
        [powershell, "-NoProfile", "-STA", "-EncodedCommand", encoded_command],
        capture_output=True,
        text=True,
        timeout=180,
        check=False,
    )
    if result.returncode != 0 or not destination.is_file():
        detail = (result.stderr or result.stdout).strip()
        raise RuntimeError(
            "Microsoft Word could not convert the .doc file."
            + (f" Details: {detail}" if detail else "")
        )


def convert_legacy_doc(source: Path, temp_dir: Path) -> Path:
    converted = temp_dir / f"{source.stem}.docx"
    word_error = None
    if sys.platform == "win32":
        try:
            convert_legacy_doc_with_word(source, converted)
            return converted
        except Exception as error:
            word_error = error

    libreoffice = find_libreoffice()
    if libreoffice:
        profile_dir = temp_dir / "libreoffice-profile"
        command = [
            libreoffice,
            f"-env:UserInstallation={profile_dir.resolve().as_uri()}",
            "--headless",
            "--convert-to",
            "docx",
            "--outdir",
            str(temp_dir),
            str(source.resolve()),
        ]
        result = subprocess.run(
            command, capture_output=True, text=True, timeout=180, check=False
        )
        if result.returncode == 0 and converted.is_file():
            return converted
        detail = (result.stderr or result.stdout).strip()
        raise RuntimeError(
            f"LibreOffice could not convert '{source.name}' to .docx."
            + (f" Details: {detail}" if detail else "")
        )

    message = (
        f"'{source.name}' is the older .doc format. Automatic conversion needs "
        "working Microsoft Word automation on Windows or LibreOffice."
    )
    if word_error:
        message += f" Word error: {word_error}"
    message += " Otherwise, save the file as .docx in Word and rerun this converter."
    raise RuntimeError(message)


def iter_paragraph_text(document: Document) -> Iterable[str]:
    """Read paragraphs in document order, including paragraphs inside tables."""
    for block in document.iter_inner_content():
        if hasattr(block, "text"):
            yield block.text
        else:
            for row in block.rows:
                for cell in row.cells:
                    for paragraph in cell.paragraphs:
                        yield paragraph.text


def parse_document(source: Path, category: str) -> tuple[list[dict], list[str]]:
    document = Document(source)
    paragraphs = [text.strip() for text in iter_paragraph_text(document) if text.strip()]

    questions: list[dict] = []
    answer_key: dict[int, str] = {}
    issues: list[str] = []
    current: dict | None = None
    section: str | None = None
    lines = [
        line.strip()
        for paragraph in paragraphs
        for line in re.split(r"[\n\v]+", paragraph)
        if line.strip()
    ]
    for line in lines:
        key_match = ANSWER_KEY.match(line)
        if key_match:
            answer_key[int(key_match.group(1))] = key_match.group(2).upper()

    def finish() -> None:
        nonlocal current, section
        if current is None:
            return

        missing = [letter for letter in "ABCD" if not current["options"].get(letter)]
        if missing:
            issues.append(
                f"Question {current['source_id']}: missing option(s) {', '.join(missing)}."
            )
        else:
            answer_letter = current["answer_letter"] or answer_key.get(
                current["source_id"]
            )
            if answer_letter not in "ABCD":
                issues.append(
                    f"Question {current['source_id']}: no answer found. "
                    "Add 'ĐÁP ÁN ĐÚNG: B' or an answer key such as '1 B'."
                )
            else:
                item = {
                    "id": current["source_id"],
                    "category": category,
                    "question": current["question"].strip(),
                    "options": [current["options"][letter].strip() for letter in "ABCD"],
                    "answer": "ABCD".index(answer_letter),
                }
                explanation = "\n".join(current["explanation"]).strip()
                if explanation:
                    item["explanation"] = explanation
                questions.append(item)

        current = None
        section = None

    for line in lines:
        if ANSWER_KEY.match(line):
            continue

        match = QUESTION.match(line)
        if match:
            finish()
            current = {
                "source_id": int(match.group(1)),
                "question": match.group(2).strip(),
                "options": {},
                "answer_letter": None,
                "explanation": [],
            }
            section = "question"
            continue

        answer_match = ANSWER.match(line)
        if answer_match and current is not None:
            current["answer_letter"] = answer_match.group(1).upper()
            section = "answer"
            continue

        explanation_match = EXPLANATION.match(line)
        if explanation_match and current is not None:
            text = explanation_match.group(1).strip()
            if text:
                current["explanation"].append(text)
            section = "explanation"
            continue

        option_match = OPTION.match(line)
        if option_match and current is not None and section in {
            "question",
            "options",
        }:
            letter, text = option_match.group(1).upper(), option_match.group(2).strip()
            current["options"][letter] = text
            section = "options"
            continue

        if current is None:
            continue

        if section == "question":
            current["question"] += f"\n{line}"
        elif section == "options" and current["options"]:
            last_option = next(reversed(current["options"]))
            current["options"][last_option] += f"\n{line}"
        elif section == "explanation":
            current["explanation"].append(line)

    finish()

    ids = [question["id"] for question in questions]
    if len(ids) != len(set(ids)):
        issues.append("Duplicate question IDs were found.")
    if not questions:
        issues.append("No complete questions were recognized.")
    return questions, issues


def output_name(source: Path) -> str:
    stem = source.stem.strip()
    return f"{stem}.json"


def default_category(source: Path) -> str:
    stem = source.stem.strip()
    normalized = stem.casefold()
    if "xstk" in normalized or "xác suất" in normalized or "xac suat" in normalized:
        return "Probability"
    if "hóa" in normalized or "hoa" in normalized or "chem" in normalized:
        return "Chemistry"
    return stem


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Batch-convert multiple-choice Word documents to question JSON.",
        epilog=(
            "Examples:\n"
            "  python convert_doc_Json.py\n"
            "  python convert_doc_Json.py --input \"XSTK 150.docx\"\n"
            "  python convert_doc_Json.py --input-dir ./data --output-dir ./json --force"
        ),
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    parser.add_argument(
        "--input",
        type=Path,
        help="Convert one .doc or .docx file. By default, discover all files in --input-dir.",
    )
    parser.add_argument(
        "--input-dir",
        type=Path,
        default=Path(__file__).resolve().parent,
        help="Folder to scan for .doc/.docx files (default: this script's folder).",
    )
    parser.add_argument(
        "--output-dir",
        type=Path,
        help="Folder for JSON output (default: same folder as each source document).",
    )
    parser.add_argument(
        "--category",
        help="Category to assign when converting one file. Defaults to its filename.",
    )
    parser.add_argument(
        "--force",
        action="store_true",
        help="Overwrite JSON files that already exist.",
    )
    args = parser.parse_args()

    if args.input:
        source = args.input.resolve()
        if not source.is_file() or source.suffix.lower() not in {".doc", ".docx"}:
            parser.error("--input must point to an existing .doc or .docx file")
        sources = [source]
    else:
        input_dir = args.input_dir.resolve()
        if not input_dir.is_dir():
            parser.error(f"Input directory does not exist: {input_dir}")
        candidates = [
            path
            for path in input_dir.iterdir()
            if path.is_file()
            and path.suffix.lower() in {".doc", ".docx"}
            and not path.name.startswith("~$")
        ]
        docx_stems = {
            path.stem.strip().casefold()
            for path in candidates
            if path.suffix.lower() == ".docx"
        }
        sources = sorted(
            (
                path
                for path in candidates
                if path.suffix.lower() != ".doc"
                or path.stem.strip().casefold() not in docx_stems
            ),
            key=lambda path: path.name.casefold(),
        )

    if not sources:
        print("No .doc or .docx files found.", file=sys.stderr)
        return 2

    failures = 0
    for source in sources:
        output_dir = (
            args.output_dir.resolve()
            if args.output_dir
            else source.parent.resolve()
        )
        output_dir.mkdir(parents=True, exist_ok=True)
        target = output_dir / output_name(source)

        if target.exists() and not args.force:
            print(f"SKIP {source.name}: {target.name} already exists (use --force).")
            continue

        try:
            with tempfile.TemporaryDirectory(prefix="quiz-word-convert-") as temp:
                temp_dir = Path(temp)
                readable_source = (
                    convert_legacy_doc(source, temp_dir)
                    if source.suffix.lower() == ".doc"
                    else source
                )
                category = args.category or default_category(source)
                questions, issues = parse_document(readable_source, category)
                if issues:
                    raise ValueError("\n".join(issues))

                target.write_text(
                    json.dumps(questions, ensure_ascii=False, indent=2) + "\n",
                    encoding="utf-8",
                )
            print(f"OK   {source.name}: {len(questions)} questions -> {target}")
        except Exception as error:
            failures += 1
            detail = str(error)
            if isinstance(error, PermissionError):
                detail += (
                    " Close the document in Word and ensure OneDrive has downloaded "
                    "the file locally, then retry."
                )
            print(f"FAIL {source.name}: {detail}", file=sys.stderr)

    return 1 if failures else 0


if __name__ == "__main__":
    raise SystemExit(main())
