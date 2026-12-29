# [공개판] 보안 마스킹: 검사 결과 가릴 비밀값이나 개인정보가 없었음.
# API 키와 비밀번호는 코드에 두지 않고, 수집한 자료와 분석 결과도 이 저장소에 넣지 않았다.
"""
OCR 추출 텍스트 강제개행 제거 스크립트
사용법:
    python ocr_merge.py <입력파일.txt>
    또는 아래 INPUT_FILE 변수에 경로를 직접 지정
"""

import sys
import re
import os

# --- 직접 경로 지정 시 여기에 입력 (예: r"C:\docs\result.txt") ---
INPUT_FILE = ""
# ----------------------------------------------------------------


def is_empty(line: str) -> bool:
    return line.strip() == ""


def is_page_divider(line: str) -> bool:
    """--- Page N --- 형식"""
    return bool(re.match(r'^---\s*Page\s+\d+\s*---\s*$', line.strip()))


def is_table_start(line: str) -> bool:
    """〈표 N〉 또는 <표 N> 으로 시작"""
    return bool(re.match(r'^[〈<]표\s*\d+[〉>]', line.strip()))


def is_footnote(line: str) -> bool:
    """숫자+닫는괄호로 시작 (1), 2), 10) …)"""
    return bool(re.match(r'^\d+\)', line.strip()))


def is_page_number(line: str) -> bool:
    """- 269 - 형식"""
    return bool(re.match(r'^-\s*\d+\s*-\s*$', line.strip()))


def merge_lines(lines: list[str]) -> list[str]:
    result: list[str] = []
    i = 0
    n = len(lines)

    while i < n:
        raw = lines[i]
        s = raw.strip()

        # ── 빈 줄 ──
        if is_empty(raw):
            result.append("")
            i += 1
            continue

        # ── 페이지 번호 제거 ──
        if is_page_number(s):
            i += 1
            continue

        # ── 페이지 구분자: 앞뒤 빈 줄 보장 ──
        if is_page_divider(s):
            if result and result[-1] != "":
                result.append("")
            result.append(s)
            result.append("")
            i += 1
            continue

        # ── 각주: 별도 단락 ──
        if is_footnote(s):
            if result and result[-1] != "":
                result.append("")
            footnote_parts = [s]
            i += 1
            while i < n:
                ns = lines[i].strip()
                if is_empty(lines[i]) or is_page_divider(ns) or is_footnote(ns) or is_table_start(ns):
                    break
                if is_page_number(ns):
                    i += 1
                    continue
                footnote_parts.append(ns)
                i += 1
            result.append(" ".join(footnote_parts))
            result.append("")
            continue

        # ── 표 영역: 줄 구조 유지 ──
        if is_table_start(s):
            if result and result[-1] != "":
                result.append("")
            while i < n and not is_empty(lines[i]):
                ls = lines[i].strip()
                if not is_page_number(ls):
                    result.append(ls)
                i += 1
            result.append("")
            continue

        # ── 일반 텍스트 단락: 빈 줄까지 이어붙이기 ──
        para_parts = [s]
        i += 1
        while i < n:
            ns = lines[i].strip()
            if is_empty(lines[i]):
                break
            if is_page_divider(ns) or is_footnote(ns) or is_table_start(ns):
                break
            if is_page_number(ns):
                i += 1
                continue
            para_parts.append(ns)
            i += 1
        result.append(" ".join(para_parts))

    return result


def normalize_empty_lines(lines: list[str]) -> list[str]:
    """연속 빈 줄 → 1개로 정규화"""
    result: list[str] = []
    prev_empty = False
    for line in lines:
        if line == "":
            if not prev_empty:
                result.append("")
            prev_empty = True
        else:
            result.append(line)
            prev_empty = False
    return result


def process_file(input_path: str) -> None:
    base, ext = os.path.splitext(input_path)
    output_path = base + "_merged" + ext

    with open(input_path, "r", encoding="utf-8") as f:
        raw_lines = f.readlines()

    # 줄 끝 개행 문자 제거
    lines = [line.rstrip("\r\n") for line in raw_lines]

    merged = merge_lines(lines)
    normalized = normalize_empty_lines(merged)

    # 파일 앞뒤 빈 줄 제거
    while normalized and normalized[0] == "":
        normalized.pop(0)
    while normalized and normalized[-1] == "":
        normalized.pop()

    with open(output_path, "w", encoding="utf-8") as f:
        f.write("\n".join(normalized) + "\n")

    print(f"저장 완료: {output_path}")


if __name__ == "__main__":
    if len(sys.argv) > 1:
        path = sys.argv[1]
    elif INPUT_FILE:
        path = INPUT_FILE
    else:
        print("사용법: python ocr_merge.py <입력파일.txt>")
        print("       또는 스크립트 상단 INPUT_FILE 변수에 경로를 직접 지정하세요.")
        sys.exit(1)

    if not os.path.isfile(path):
        print(f"오류: 파일을 찾을 수 없습니다 → {path}")
        sys.exit(1)

    process_file(path)
