#!/usr/bin/env python3
"""Run Hamlet prompt experiment (C2/C3/C4) with Claude and export CSV."""

from __future__ import annotations

import argparse
import csv
import datetime as dt
import os
import re
import sys
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Tuple
import xml.etree.ElementTree as ET

from anthropic import Anthropic
from dotenv import load_dotenv

XML_NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
XML_NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS = {"a": XML_NS_MAIN}

OUTPUT_COLUMNS = [
    "character",
    "condition",
    "stimulus_id",
    "stimulus_text",
    "response_text",
    "token_count",
    "timestamp",
]

@dataclass
class PromptCondition:
    condition: str
    prompt_ko: str
    prompt_en: str


@dataclass
class Stimulus:
    stimulus_id: str
    category: str
    text_ko: str
    text_en: str

    @property
    def default_text(self) -> str:
        return self.text_ko if self.text_ko.strip() else self.text_en


def col_to_index(cell_ref: str) -> int:
    match = re.match(r"([A-Z]+)", cell_ref)
    if not match:
        return -1
    letters = match.group(1)
    value = 0
    for ch in letters:
        value = value * 26 + (ord(ch) - 64)
    return value


def _shared_strings(zf: zipfile.ZipFile) -> List[str]:
    if "xl/sharedStrings.xml" not in zf.namelist():
        return []
    root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
    strings: List[str] = []
    for si in root.findall("a:si", NS):
        texts = [node.text or "" for node in si.findall(".//a:t", NS)]
        strings.append("".join(texts))
    return strings


def _workbook_sheets(zf: zipfile.ZipFile) -> Dict[str, str]:
    wb = ET.fromstring(zf.read("xl/workbook.xml"))
    rels = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    rel_map = {
        rel.attrib["Id"]: rel.attrib["Target"].lstrip("/")
        for rel in rels.findall("{http://schemas.openxmlformats.org/package/2006/relationships}Relationship")
    }
    sheet_paths: Dict[str, str] = {}
    for sheet in wb.findall("a:sheets/a:sheet", {"a": XML_NS_MAIN, "r": XML_NS_REL}):
        name = sheet.attrib["name"]
        rel_id = sheet.attrib[f"{{{XML_NS_REL}}}id"]
        target = rel_map[rel_id]
        if not target.startswith("xl/"):
            target = f"xl/{target}"
        sheet_paths[name] = target
    return sheet_paths


def _read_sheet_rows(zf: zipfile.ZipFile, sheet_path: str, sst: List[str]) -> List[Dict[int, str]]:
    root = ET.fromstring(zf.read(sheet_path))
    rows: List[Dict[int, str]] = []
    for row in root.findall("a:sheetData/a:row", NS):
        row_data: Dict[int, str] = {}
        for cell in row.findall("a:c", NS):
            ref = cell.attrib.get("r", "")
            col_idx = col_to_index(ref)
            if col_idx < 1:
                continue
            cell_type = cell.attrib.get("t")
            val_node = cell.find("a:v", NS)
            value = ""
            if cell_type == "s" and val_node is not None and val_node.text is not None:
                sst_idx = int(val_node.text)
                value = sst[sst_idx] if sst_idx < len(sst) else ""
            elif cell_type == "inlineStr":
                parts = [n.text or "" for n in cell.findall(".//a:t", NS)]
                value = "".join(parts)
            elif val_node is not None and val_node.text is not None:
                value = val_node.text
            if value.strip():
                row_data[col_idx] = value
        if row_data:
            rows.append(row_data)
    return rows


def load_experiment_from_xlsx(xlsx_path: Path) -> Tuple[Dict[str, PromptCondition], List[Stimulus]]:
    with zipfile.ZipFile(xlsx_path) as zf:
        sst = _shared_strings(zf)
        sheets = _workbook_sheets(zf)

        if "1_프롬프트_설계_근거" not in sheets:
            raise ValueError("시트 '1_프롬프트_설계_근거'를 찾지 못했습니다.")
        if "3_자극_설계" not in sheets:
            raise ValueError("시트 '3_자극_설계'를 찾지 못했습니다.")

        prompt_rows = _read_sheet_rows(zf, sheets["1_프롬프트_설계_근거"], sst)
        stimulus_rows = _read_sheet_rows(zf, sheets["3_자극_설계"], sst)

    conditions: Dict[str, PromptCondition] = {}
    for row in prompt_rows:
        condition = row.get(1, "").strip().upper()
        prompt_ko = row.get(5, "").strip()
        prompt_en = row.get(6, "").strip()
        if condition in {"C2", "C3", "C4"} and prompt_ko:
            conditions[condition] = PromptCondition(
                condition=condition,
                prompt_ko=prompt_ko,
                prompt_en=prompt_en,
            )

    missing = {"C2", "C3", "C4"} - set(conditions.keys())
    if missing:
        missing_text = ", ".join(sorted(missing))
        raise ValueError(f"조건 프롬프트를 찾지 못했습니다: {missing_text}")

    stimuli: List[Stimulus] = []
    for row in stimulus_rows:
        stimulus_id = row.get(1, "").strip().upper()
        if not stimulus_id.startswith("S"):
            continue
        stimuli.append(
            Stimulus(
                stimulus_id=stimulus_id,
                category=row.get(2, "").strip(),
                text_ko=row.get(3, "").strip(),
                text_en=row.get(4, "").strip(),
            )
        )

    if not stimuli:
        raise ValueError("자극 목록(S1~)을 찾지 못했습니다.")
    stimuli.sort(key=lambda s: int(re.sub(r"[^0-9]", "", s.stimulus_id) or "9999"))

    return conditions, stimuli


def ask_claude(client: Anthropic, model: str, system_prompt: str, stimulus_text: str, max_tokens: int) -> Tuple[str, int]:
    msg = client.messages.create(
        model=model,
        max_tokens=max_tokens,
        temperature=0.7,
        system=system_prompt,
        messages=[
            {"role": "user", "content": stimulus_text},
        ],
    )
    text_parts: List[str] = []
    for block in msg.content:
        if getattr(block, "type", None) == "text":
            text_parts.append(block.text)
    response_text = "\n".join(part.strip() for part in text_parts if part.strip()).strip()
    token_count = getattr(getattr(msg, "usage", None), "output_tokens", 0) or 0
    return response_text, token_count


def resolve_system_prompt(prompt_ko: str, prompt_en: str, prompt_source: str, output_language: str) -> str:
    if prompt_source == "english":
        base = prompt_en or prompt_ko
    else:
        base = prompt_ko

    if output_language == "ko":
        return (
            f"{base}\n\n"
            "Output language rule: Write the final response entirely in Korean. "
            "Keep proper nouns (e.g., Horatio, Claudius, Ophelia) in their original form."
        )
    if output_language == "en":
        return base

    return f"{base}\n\nOutput language rule: Write the final response entirely in {output_language}."


def run_experiment(
    xlsx_path: Path,
    output_csv: Path,
    model: str,
    condition_filter: Optional[Iterable[str]],
    stimulus_filter: Optional[Iterable[str]],
    language: str,
    prompt_source: str,
    output_language: str,
    max_tokens: int,
) -> None:
    load_dotenv()
    api_key = os.environ.get("ANTHROPIC_API_KEY")
    if not api_key:
        raise RuntimeError("환경 변수 ANTHROPIC_API_KEY 가 필요합니다.")

    conditions, stimuli = load_experiment_from_xlsx(xlsx_path)

    selected_conditions = sorted({c.upper() for c in (condition_filter or conditions.keys())})
    selected_stimuli = {s.upper() for s in (stimulus_filter or [x.stimulus_id for x in stimuli])}

    invalid_conds = [c for c in selected_conditions if c not in conditions]
    if invalid_conds:
        raise ValueError(f"유효하지 않은 condition: {', '.join(invalid_conds)}")

    filtered_stimuli = [s for s in stimuli if s.stimulus_id.upper() in selected_stimuli]
    if not filtered_stimuli:
        raise ValueError("선택된 자극이 없습니다. --stimuli 값을 확인하세요.")

    client = Anthropic(api_key=api_key)
    rows: List[Dict[str, str]] = []

    for cond in selected_conditions:
        system_prompt = resolve_system_prompt(
            prompt_ko=conditions[cond].prompt_ko,
            prompt_en=conditions[cond].prompt_en,
            prompt_source=prompt_source,
            output_language=output_language,
        )
        for stim in filtered_stimuli:
            stimulus_text = stim.text_en if language.lower() == "en" else stim.default_text
            response_text, token_count = ask_claude(
                client=client,
                model=model,
                system_prompt=system_prompt,
                stimulus_text=stimulus_text,
                max_tokens=max_tokens,
            )
            rows.append(
                {
                    "character": "hamlet",
                    "condition": cond,
                    "stimulus_id": stim.stimulus_id,
                    "stimulus_text": stimulus_text,
                    "response_text": response_text,
                    "token_count": str(token_count),
                    "timestamp": dt.datetime.now(dt.timezone.utc).isoformat(),
                }
            )
            print(f"[OK] {cond} - {stim.stimulus_id}")

    output_csv.parent.mkdir(parents=True, exist_ok=True)
    with output_csv.open("w", newline="", encoding="utf-8-sig") as fp:
        writer = csv.DictWriter(fp, fieldnames=OUTPUT_COLUMNS)
        writer.writeheader()
        writer.writerows(rows)

    print(f"\n완료: {output_csv}")
    print(f"생성 행 수: {len(rows)}")


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Hamlet prompt experiment runner (Claude API).")
    parser.add_argument(
        "--xlsx",
        default="data/hamlet_experiment.xlsx",
        help="실험 설계 엑셀 경로",
    )
    parser.add_argument(
        "--output",
        default="responses.csv",
        help="출력 CSV 경로",
    )
    parser.add_argument(
        "--model",
        default="claude-sonnet-4-5",
        help="Claude 모델명 (예: claude-sonnet-4-5)",
    )
    parser.add_argument(
        "--conditions",
        nargs="*",
        help="실행할 조건 목록 (예: C2 C3 C4). 미지정 시 전체",
    )
    parser.add_argument(
        "--stimuli",
        nargs="*",
        help="실행할 자극 목록 (예: S1 S2). 미지정 시 전체",
    )
    parser.add_argument(
        "--language",
        choices=["ko", "en"],
        default="en",
        help="자극 입력 언어",
    )
    parser.add_argument(
        "--prompt-source",
        choices=["english", "excel"],
        default="english",
        help="조건 프롬프트 소스 (english: 엑셀 영문 컬럼, excel: 엑셀 원문)",
    )
    parser.add_argument(
        "--output-language",
        default="ko",
        help="모델 최종 응답 언어 (기본: ko)",
    )
    parser.add_argument(
        "--max-tokens",
        type=int,
        default=500,
        help="응답 최대 토큰 수",
    )
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    try:
        run_experiment(
            xlsx_path=Path(args.xlsx),
            output_csv=Path(args.output),
            model=args.model,
            condition_filter=args.conditions,
            stimulus_filter=args.stimuli,
            language=args.language,
            prompt_source=args.prompt_source,
            output_language=args.output_language,
            max_tokens=args.max_tokens,
        )
        return 0
    except Exception as exc:  # pylint: disable=broad-except
        print(f"오류: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
