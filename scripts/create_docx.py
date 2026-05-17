"""
회의록 요약본을 워드(.docx) 파일로 저장하는 스크립트.
"""

import argparse
import sys
from pathlib import Path

try:
    from docx import Document
    from docx.shared import Pt, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
except ImportError:
    print("python-docx가 필요합니다. 설치: pip install python-docx")
    sys.exit(1)


def add_section_heading(doc, text):
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.bold = True
    run.font.size = Pt(13)
    run.font.color.rgb = RGBColor(0x1F, 0x49, 0x7D)
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)


def add_sub_heading(doc, text):
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.bold = True
    run.font.size = Pt(11)
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)


def add_bullets(doc, text):
    """줄바꿈으로 구분된 불릿 항목을 추가한다."""
    lines = [l.strip() for l in text.strip().splitlines() if l.strip()]
    for line in lines:
        # "- " 또는 "• " 접두어 제거
        line = line.lstrip("-•·").strip()
        if line:
            p = doc.add_paragraph(line, style="List Bullet")
            p.paragraph_format.space_after = Pt(2)


def build_docx(org: str, date: str, summary: str, decisions: str, apply: str, output: str):
    doc = Document()

    # 제목
    title = doc.add_heading(f"{org} 방문 회의록 요약", level=1)
    title.runs[0].font.color.rgb = RGBColor(0x1F, 0x49, 0x7D)
    doc.add_paragraph(f"방문 일자: {date}")

    doc.add_paragraph()  # 여백

    # 1. 요약본
    add_section_heading(doc, "1. 요약본")
    add_bullets(doc, summary)

    # 2. 핵심 결정사항
    add_section_heading(doc, "2. 핵심 결정사항")
    add_bullets(doc, decisions)

    # 3. 우리 단체에 적용할 점
    add_section_heading(doc, "3. 우리 단체에 적용할 점")

    # apply 텍스트에서 벤치마킹/실행 파트 분리 시도
    benchmark_lines = []
    action_lines = []
    current = None

    for line in apply.strip().splitlines():
        stripped = line.strip()
        if not stripped:
            continue
        low = stripped.lower()
        if "벤치마킹" in low or "benchmark" in low:
            current = "benchmark"
            continue
        elif "실행" in low or "action" in low or "액션" in low:
            current = "action"
            continue
        elif stripped.startswith("-") or stripped.startswith("•"):
            item = stripped.lstrip("-•·").strip()
            if current == "action":
                action_lines.append(item)
            else:
                benchmark_lines.append(item)

    if benchmark_lines or action_lines:
        add_sub_heading(doc, "[벤치마킹 포인트]")
        for item in benchmark_lines:
            p = doc.add_paragraph(item, style="List Bullet")
            p.paragraph_format.space_after = Pt(2)

        add_sub_heading(doc, "[실행 가능한 것]")
        for item in action_lines:
            p = doc.add_paragraph(item, style="List Bullet")
            p.paragraph_format.space_after = Pt(2)
    else:
        add_bullets(doc, apply)

    # 저장
    out_path = Path(output)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))
    print(f"저장 완료: {out_path}")


def main():
    parser = argparse.ArgumentParser(description="회의록 요약본을 워드 파일로 저장")
    parser.add_argument("--org", required=True, help="방문 기관명")
    parser.add_argument("--date", required=True, help="방문 날짜 (YYYY-MM-DD)")
    parser.add_argument("--summary", required=True, help="요약본 내용")
    parser.add_argument("--decisions", required=True, help="핵심 결정사항 내용")
    parser.add_argument("--apply", required=True, help="우리 단체에 적용할 점 내용")
    parser.add_argument("--output", required=True, help="저장할 파일 경로 (.docx)")
    args = parser.parse_args()

    build_docx(
        org=args.org,
        date=args.date,
        summary=args.summary,
        decisions=args.decisions,
        apply=args.apply,
        output=args.output,
    )


if __name__ == "__main__":
    main()
