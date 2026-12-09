# -*- coding: utf-8 -*-
"""
학교알리미(schoolinfo.go.kr) 2026년 공시 첨부파일 수집 도구 (초등학교용)

받는 것
  - 2-가 학교교육과정 편성ㆍ운영 및 평가에 관한 사항 : 2026년 공시 첨부 전부
  - 4-가 교과별(학년별) 교수ㆍ학습 및 평가계획에 관한 사항 :
        2026년 1차(1학기), 3차(2학기) 첨부
        (② 학업성적관리 규정 파일은 받지 않고 파일명만 기록)

저장 위치
  체크표가 있는 폴더\\E열\\F열\\2-가\\
                              \\4-가_1학기\\
                              \\4-가_2학기\\
  기록: 체크표가 있는 폴더\\manifest.csv

사용 예
  python schoolinfo_collect.py "_수집체크표_전국시험수집.xlsx" --limit 1 --headed
  python schoolinfo_collect.py "_수집체크표_전국시험수집.xlsx" --limit 2
  python schoolinfo_collect.py "_수집체크표_전국시험수집.xlsx"
"""

import argparse
import csv
import json
import os
import random
import re
import sys
import time
import zipfile
import zlib
from pathlib import Path

try:
    import openpyxl
except ImportError:
    sys.exit("openpyxl이 없습니다:  pip install openpyxl")
try:
    from playwright.sync_api import sync_playwright, TimeoutError as PWTimeout
except ImportError:
    sys.exit("playwright가 없습니다:  pip install playwright  후  python -m playwright install chromium")

YEAR = "2026"
BASE = "https://www.schoolinfo.go.kr"
SCHOOL_URL = BASE + "/ei/ss/Pneiss_b01_s0.do?SHL_IDF_CD={}"

# 항목 설정: (항목번호, 저장폴더, 학기, 받을 공시 차수 목록 또는 None=2026년 전부)
TARGETS = [
    ("2-가", "2-가", "", None),
    ("4-가", "4-가_1학기", "1학기", ["1"]),
    ("4-가", "4-가_2학기", "2학기", ["3"]),
]
SKIP_SECTION_KEYWORD = "학업성적"  # 이 구역의 파일은 이름만 기록

FIELDS = ["폴더", "학교명", "SHL_IDF_CD", "항목", "학기", "공시 차수", "파일명", "크기", "상태", "비고"]

# 상태 값
ST_OK = "완료"
ST_EXIST = "기존파일"
ST_NAME_ONLY = "파일명만기록"
ST_NONE = "공시없음"
ST_ONLY_2025 = "2025년만있음"
ST_YEAR_MISMATCH = "본문연도불일치"
ST_FAIL = "실패"

UUID_RE = re.compile(r"[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}")
SHL_RE = re.compile(r"SHL_IDF_CD=([^\"'&\s)]+)")


# ---------------------------------------------------------------- 공통 함수
def log(*a):
    print(*a, flush=True)


def pause(lo=2.0, hi=3.0):
    time.sleep(random.uniform(lo, hi))


def safe_name(name, maxlen=150):
    """윈도우에서 쓸 수 없는 문자를 바꾸고 길이를 줄인다."""
    name = re.sub(r'[\\/:*?"<>|\x00-\x1f]', "_", str(name)).strip().rstrip(". ")
    if not name:
        name = "_"
    if len(name) > maxlen:
        stem, ext = os.path.splitext(name)
        name = stem[: maxlen - len(ext)] + ext
    return name


MAX_PATH = 240  # 윈도우 경로 한도(260자)보다 여유 있게


def fit_name(folder: Path, name: str) -> str:
    """폴더 경로 + 파일명이 MAX_PATH를 넘지 않게 파일명을 줄인다."""
    room = max(40, MAX_PATH - len(str(folder.resolve())) - 1)
    return safe_name(name, maxlen=min(150, room))


def unique_path(folder: Path, name: str, taken: set) -> Path:
    p = folder / name
    stem, ext = os.path.splitext(name)
    i = 2
    while str(p).lower() in taken:
        p = folder / f"{stem}({i}){ext}"
        i += 1
    taken.add(str(p).lower())
    return p


def clean_title(title):
    """a.file_name 의 title 속성에서 '... 한글문서 첨부파일' 꼬리를 뗀다."""
    t = (title or "").strip()
    t = re.sub(r"\s+\S*\s*첨부파일$", "", t)
    return t


# ---------------------------------------------------------------- 체크표 읽기
def extract_shl(cell):
    texts = []
    if cell.value is not None:
        texts.append(str(cell.value))
    if cell.hyperlink is not None and cell.hyperlink.target:
        texts.append(cell.hyperlink.target)
    for t in texts:
        m = SHL_RE.search(t)
        if m:
            return m.group(1)
        m = UUID_RE.search(t)
        if m:
            return m.group(0)
    return ""


def read_checklist(xlsx: Path, sheet_name: str):
    wb = openpyxl.load_workbook(xlsx, data_only=False)
    if sheet_name not in wb.sheetnames:
        sys.exit(f"'{sheet_name}' 탭이 없습니다. 있는 탭: {wb.sheetnames}")
    ws = wb[sheet_name]
    rows = []
    for r in range(1, ws.max_row + 1):
        e = ws.cell(r, 5).value  # E열 폴더
        f = ws.cell(r, 6).value  # F열 학교 폴더명
        shl = extract_shl(ws.cell(r, 12))  # L열 학교알리미 주소
        if not shl or not f:
            continue
        rows.append({
            "row": r,
            "folder": str(e or "").strip(),
            "school": str(f).strip(),
            "fullname": str(ws.cell(r, 4).value or "").strip(),  # D열 학교명
            "shl": shl.strip(),
        })
    return rows


# ---------------------------------------------------------------- manifest / 진행기록
class Manifest:
    def __init__(self, path: Path):
        self.path = path
        self.rows = []
        if path.exists():
            with open(path, encoding="utf-8-sig", newline="") as fp:
                self.rows = list(csv.DictReader(fp))

    def replace_school(self, shl, new_rows):
        self.rows = [r for r in self.rows if r.get("SHL_IDF_CD") != shl] + new_rows
        self.save()

    def save(self):
        tmp = self.path.with_suffix(".tmp")
        with open(tmp, "w", encoding="utf-8-sig", newline="") as fp:
            w = csv.DictWriter(fp, fieldnames=FIELDS, extrasaction="ignore")
            w.writeheader()
            w.writerows(self.rows)
        os.replace(tmp, self.path)


class Progress:
    def __init__(self, path: Path):
        self.path = path
        self.done = {}
        if path.exists():
            try:
                self.done = json.loads(path.read_text(encoding="utf-8"))
            except Exception:
                self.done = {}

    def is_done(self, shl):
        return shl in self.done

    def mark(self, shl, school):
        self.done[shl] = {"학교명": school, "완료시각": time.strftime("%Y-%m-%d %H:%M:%S")}
        self.path.write_text(json.dumps(self.done, ensure_ascii=False, indent=1), encoding="utf-8")


# ---------------------------------------------------------------- 본문 연도 확인
def hwp_text(path: Path, limit=6000):
    try:
        import olefile
    except ImportError:
        return None
    try:
        ole = olefile.OleFileIO(str(path))
        header = ole.openstream("FileHeader").read()
        compressed = bool(header[36] & 1)
        data = ole.openstream("BodyText/Section0").read()
        ole.close()
        if compressed:
            data = zlib.decompress(data, -15)
        # 레코드에서 문단 글자(태그 67)만 모은다
        out, i = [], 0
        while i + 4 <= len(data) and sum(len(x) for x in out) < limit:
            h = int.from_bytes(data[i:i + 4], "little")
            tag, size = h & 0x3FF, (h >> 20) & 0xFFF
            i += 4
            if size == 0xFFF:
                size = int.from_bytes(data[i:i + 4], "little")
                i += 4
            if tag == 67:
                out.append(data[i:i + size].decode("utf-16-le", "ignore"))
            i += size
        return re.sub(r"[\x00-\x1f]", " ", "".join(out))[:limit]
    except Exception:
        return None


def hwpx_text(path: Path, limit=6000):
    try:
        with zipfile.ZipFile(path) as z:
            names = sorted(n for n in z.namelist() if re.match(r"Contents/section\d+\.xml", n))
            if not names:
                return None
            xml = z.read(names[0]).decode("utf-8", "ignore")
        return re.sub(r"<[^>]+>", " ", xml)[:limit]
    except Exception:
        return None


def pdf_text(path: Path, limit=10000, pages=3):
    try:
        from pypdf import PdfReader
    except ImportError:
        return None
    try:
        r = PdfReader(str(path))
        t = " ".join((r.pages[i].extract_text() or "") for i in range(min(pages, len(r.pages))))
        return t[:limit] if t.strip() else None
    except Exception:
        return None


def year_check(path: Path, filename: str):
    """본문(없으면 파일명)의 'OOOO학년도'가 모두 2026보다 앞이면 불일치로 본다.
    2027학년도처럼 뒤 연도(학사일정의 다음 해 표기 등)는 문제로 보지 않는다."""
    ext = path.suffix.lower()
    text = None
    if ext == ".hwp":
        text = hwp_text(path, limit=10000)
    elif ext == ".hwpx":
        text = hwpx_text(path, limit=10000)
    elif ext == ".pdf":
        text = pdf_text(path)
    if text:
        years = re.findall(r"(20\d\d)\s*학\s*년\s*도", text)
        if years:
            if max(int(y) for y in years) < int(YEAR):
                return True, f"본문 연도 {sorted(set(years))}"
            return False, ""
    fy = re.findall(r"(20\d\d)", filename)
    if fy and max(int(y) for y in fy) < int(YEAR):
        return True, f"파일명 연도 {sorted(set(fy))}"
    return False, ("" if text else "본문 미확인")


# ---------------------------------------------------------------- 브라우저 작업
def open_school(page, shl):
    pause()
    page.goto(SCHOOL_URL.format(shl), wait_until="domcontentloaded", timeout=60000)
    page.wait_for_selector("#gsYear", timeout=30000)
    cur = page.eval_on_selector("#gsYear", "e=>e.value")
    if cur != YEAR:
        opts = page.eval_on_selector_all("#gsYear option", "els=>els.map(e=>e.value)")
        if YEAR in opts:
            pause()
            page.select_option("#gsYear", YEAR)
            page.click("#gsYearBtn")
            page.wait_for_selector("#gsYear", timeout=30000)
    title = page.title()
    return title.split(" 학교정보")[0].strip()


def open_item(page, item_no):
    """공시항목 링크를 눌러 #gongsiInfo 에 내용을 띄운다. 링크가 없으면 False."""
    link = page.locator(f"a[onclick*=\"loadGongSi(\"][onclick*=\"'{item_no}'\"]")
    if link.count() == 0:
        return False
    pause()
    with page.expect_response(lambda r: "/ei/pp/" in r.url, timeout=60000):
        link.first.evaluate("e => e.click()")  # 다른 탭에 숨어 있어도 누를 수 있게
    page.wait_for_selector("#gongsiInfo .tabtt", timeout=30000)
    page.wait_for_timeout(500)
    return True


def list_options(page):
    return page.eval_on_selector_all(
        "#gongsiInfo #select_trans_dt option",
        "els=>els.map(e=>({v:e.value, t:e.innerText.trim(), s:e.selected}))")


def select_option(page, value):
    cur = page.eval_on_selector("#gongsiInfo #select_trans_dt", "e=>e.value")
    if cur == value:
        return
    pause()
    page.select_option("#gongsiInfo #select_trans_dt", value)
    with page.expect_response(lambda r: "/ei/pp/" in r.url, timeout=60000):
        page.locator("#gongsiInfo a.choicebtn").first.evaluate("e => e.click()")
    page.wait_for_selector("#gongsiInfo .tabtt", timeout=30000)
    page.wait_for_timeout(500)
    cur = page.eval_on_selector("#gongsiInfo #select_trans_dt", "e=>e.value")
    if cur != value:
        raise RuntimeError(f"공시년월 {value} 선택 실패(현재 {cur})")


def list_files(page):
    """현재 화면의 첨부 목록: [{idx, title, label, section}]"""
    return page.evaluate("""() => {
        const out = [];
        document.querySelectorAll('#gongsiInfo a.file_name').forEach((a, i) => {
            const wrap = a.closest('.table_wrap');
            const sec = wrap ? (wrap.querySelector('.intt')?.innerText || '') : '';
            out.push({idx: i, title: a.getAttribute('title') || '', label: a.innerText.trim(),
                      section: sec.trim()});
        });
        return out;
    }""")


def download_file(page, idx, folder: Path, taken: set, fallback_name: str):
    pause()
    with page.expect_download(timeout=120000) as di:
        page.locator("#gongsiInfo a.file_name").nth(idx).evaluate("e => e.click()")
    d = di.value
    fail = d.failure()
    if fail:
        raise RuntimeError(f"다운로드 실패: {fail}")
    name = fit_name(folder, d.suggested_filename or fallback_name)
    folder.mkdir(parents=True, exist_ok=True)
    target = unique_path(folder, name, taken)
    d.save_as(str(target))
    return target


def label_size(label):
    m = re.search(r"\(([\d.,]+\s*[KMG]?B)\)\s*$", label)
    return m.group(1) if m else ""


def label_name(f):
    t = clean_title(f["title"])
    if t:
        return t
    return re.sub(r"\(([\d.,]+\s*[KMG]?B)\)\s*$", "", f["label"]).strip()


# ---------------------------------------------------------------- 학교 1곳 처리
def process_school(page, info, base_dir: Path, dry_run=False):
    folder_name = info["folder"]
    school = info["school"]
    shl = info["shl"]
    school_dir = base_dir / safe_name(folder_name) / safe_name(school) if folder_name \
        else base_dir / safe_name(school)
    rows = []

    def add(item, term, chasu, fname, size, status, note=""):
        rows.append({"폴더": folder_name, "학교명": school, "SHL_IDF_CD": shl, "항목": item,
                     "학기": term, "공시 차수": chasu, "파일명": fname, "크기": size,
                     "상태": status, "비고": note})

    site_name = open_school(page, shl)
    check = info.get("fullname") or school
    if site_name and site_name.replace(" ", "") != check.replace(" ", ""):
        log(f"   ※ 사이트 학교명 '{site_name}' / 체크표 '{check}'")

    opened_item = None
    for item_no, sub, term, chasus in TARGETS:
        out_dir = school_dir / sub
        taken = set()
        if opened_item != item_no:
            if not open_item(page, item_no):
                add(item_no, term, "", "", "", ST_NONE, "학교 화면에 공시항목 없음")
                continue
            opened_item = item_no
        opts = list_options(page)
        values = [o["v"] for o in opts]
        if chasus is None:
            wanted = [v for v in values if v.startswith(YEAR)]
        else:
            wanted = [YEAR + c for c in chasus]

        for want in wanted:
            chasu_txt = f"{want[4:]}차"
            if want not in values:
                other = [o["t"] for o in opts if o["v"].startswith(YEAR)]
                has_2025 = any(v.startswith("2025") for v in values)
                st = ST_ONLY_2025 if (has_2025 and not other) else ST_NONE
                note = ("2026년 다른 차수: " + ", ".join(other)) if other else \
                       ("공시년월 목록: " + ", ".join(o["t"] for o in opts) if opts else "공시년월 목록 없음")
                add(item_no, term, chasu_txt, "", "", st, note)
                continue
            select_option(page, want)
            files = list_files(page)
            if not files:
                add(item_no, term, chasu_txt, "", "", ST_NONE, "첨부 없음")
                continue
            for f in files:
                fname = label_name(f)
                size_disp = label_size(f["label"])
                if SKIP_SECTION_KEYWORD in f["section"] or SKIP_SECTION_KEYWORD in fname:
                    add(item_no, term, chasu_txt, fname, size_disp, ST_NAME_ONLY, f["section"])
                    continue
                note_extra = ""
                if term == "1학기" and "2학기" in fname:
                    note_extra = "파일명에 2학기 표기"
                elif term == "2학기" and "1학기" in fname:
                    note_extra = "파일명에 1학기 표기"
                existing = out_dir / fit_name(out_dir, fname)
                if existing.exists() and existing.stat().st_size > 0 and str(existing).lower() not in taken:
                    taken.add(str(existing).lower())
                    bad, why = year_check(existing, existing.name)
                    add(item_no, term, chasu_txt, existing.name, existing.stat().st_size,
                        ST_YEAR_MISMATCH if bad else ST_EXIST,
                        "; ".join(x for x in [why, note_extra] if x))
                    continue
                if dry_run:
                    add(item_no, term, chasu_txt, fname, size_disp, "미리보기", note_extra)
                    continue
                try:
                    path = download_file(page, f["idx"], out_dir, taken, fname)
                    bad, why = year_check(path, path.name)
                    note = "; ".join(x for x in [why, note_extra] if x)
                    add(item_no, term, chasu_txt, path.name, path.stat().st_size,
                        ST_YEAR_MISMATCH if bad else ST_OK, note)
                    log(f"   [{sub}] {path.name} ({path.stat().st_size:,} B){' ※' + why if bad else ''}")
                except Exception as ex:
                    add(item_no, term, chasu_txt, fname, size_disp, ST_FAIL, str(ex)[:200])
                    log(f"   [{sub}] 실패: {fname} - {ex}")
        if chasus is None and not wanted:
            has_2025 = any(v.startswith("2025") for v in values)
            add(item_no, term, "", "", "", ST_ONLY_2025 if has_2025 else ST_NONE,
                "공시년월 목록: " + ", ".join(o["t"] for o in opts) if opts else "공시년월 목록 없음")
    return rows



# ---------------------------------------------------------------- 체크표 G~K열 채우기
AUTO_MARK = "[자동] "
GOT = (ST_OK, ST_EXIST)  # 확보로 치는 상태


def judge_school(rows):
    """manifest 행들로 G(2-가), H(4-가), I(형식), J(2026 공시 없음), K(비고)를 정한다."""
    def files(item, term=None, statuses=GOT):
        return [r for r in rows if r["항목"] == item and (term is None or r["학기"] == term)
                and r["상태"] in statuses and r["파일명"]]

    g_files = files("2-가")
    h1, h2 = files("4-가", "1학기"), files("4-가", "2학기")
    got_files = g_files + h1 + h2
    mismatch = [r for r in rows if r["상태"] == ST_YEAR_MISMATCH]
    fails = [r for r in rows if r["상태"] == ST_FAIL]
    only2025 = sorted({f'{r["항목"]}{(" " + r["학기"]) if r["학기"] else ""}'
                       for r in rows if r["상태"] == ST_ONLY_2025})
    none = sorted({f'{r["항목"]}{(" " + r["학기"]) if r["학기"] else ""}'
                   for r in rows if r["상태"] == ST_NONE})

    G = "Y" if g_files else ""
    H = "Y" if (h1 and h2) else ""
    exts = []
    for r in got_files + mismatch:
        e = os.path.splitext(r["파일명"])[1].lstrip(".").lower()
        if e and e not in exts:
            exts.append(e)
    I = "·".join(exts)
    has_any_2026 = any(r["파일명"] and r["상태"] in (ST_OK, ST_EXIST, ST_YEAR_MISMATCH, ST_NAME_ONLY)
                       for r in rows)
    J = "Y" if (not has_any_2026 and not fails) else ""

    notes = [f"2-가 {len(g_files)}개, 4-가 1학기 {len(h1)}개·2학기 {len(h2)}개"]
    if h1 and not h2:
        notes.append("평가계획 2학기 없음")
    if h2 and not h1:
        notes.append("평가계획 1학기 없음")
    if only2025:
        notes.append("2025년만있음: " + ", ".join(only2025))
    if none and not J:
        notes.append("공시없음: " + ", ".join(none))
    swap = [r for r in got_files if "표기" in (r.get("비고") or "")]
    if swap:
        notes.append("학기 표기 확인: " + ", ".join(sorted({r["학기"] + " 파일에 " + ("2학기" if r["학기"] == "1학기" else "1학기") + " 표기" for r in swap})))
    zips = [r for r in got_files if r["파일명"].lower().endswith((".zip", ".egg", ".7z", ".alz"))]
    if zips:
        notes.append("압축 묶음 " + ", ".join(f'{r["항목"]}{(" " + r["학기"]) if r["학기"] else ""}' for r in zips))
    if mismatch:
        notes.append(f"본문연도불일치 {len(mismatch)}개(확인 필요)")
    if fails:
        notes.append(f"실패 {len(fails)}개(다시 실행)")
    return G, H, I, J, AUTO_MARK + "; ".join(notes)


def fill_checklist(xlsx: Path, sheet_name: str, manifest_rows, only_shl=None):
    """수집현황 탭 G~K열을 manifest 기준으로 채운다.
    - K가 비어 있거나 [자동]으로 시작하는 행: G~K를 판정 결과로 다시 쓴다.
    - K를 직접 고친 행: G·H·J는 Y만 더하고, I는 빈칸일 때만 채운다.
    돌려주는 값: 고친 학교 수, 저장 못 하면 -1"""
    by_shl = {}
    for r in manifest_rows:
        by_shl.setdefault(r.get("SHL_IDF_CD", ""), []).append(r)
    backup = xlsx.with_name(xlsx.stem + "_backup" + xlsx.suffix)
    if not backup.exists():
        import shutil
        shutil.copy2(xlsx, backup)
    wb = openpyxl.load_workbook(xlsx)
    ws = wb[sheet_name]
    changed = 0
    for r in range(2, ws.max_row + 1):
        shl = extract_shl(ws.cell(r, 12))
        if not shl or shl not in by_shl or (only_shl and shl not in only_shl):
            continue
        rows = by_shl[shl]
        if any(x["상태"] == "미리보기" for x in rows):
            continue
        G, H, I, J, K = judge_school(rows)
        k = ws.cell(r, 11).value
        auto = not k or str(k).startswith(AUTO_MARK)
        if auto:  # 도구가 관리하는 행: 판정 결과로 다시 씀
            for col, val in ((7, G), (8, H), (9, I), (10, J), (11, K)):
                ws.cell(r, col).value = val or None
        else:  # K를 직접 고친 행: Y만 더하고 지우지 않음
            for col, val in ((7, G), (8, H), (10, J)):
                if val:
                    ws.cell(r, col).value = val
            if I and not ws.cell(r, 9).value:
                ws.cell(r, 9).value = I
        changed += 1
    try:
        wb.save(xlsx)
    except PermissionError:
        log("   ※ 체크표가 엑셀에서 열려 있어 G~K열을 저장하지 못했습니다. 닫으면 다음 학교에서 다시 저장합니다.")
        return -1
    return changed


SUBDIR = {("2-가", ""): "2-가", ("4-가", "1학기"): "4-가_1학기", ("4-가", "2학기"): "4-가_2학기"}


def recheck(manifest, base_dir: Path):
    """사이트에 접속하지 않고, 받아 둔 파일로 본문 연도 판정만 다시 한다."""
    changed = missing = 0
    for r in manifest.rows:
        if r["상태"] not in (ST_OK, ST_EXIST, ST_YEAR_MISMATCH) or not r["파일명"]:
            continue
        sub = SUBDIR.get((r["항목"], r["학기"]))
        folder = base_dir / safe_name(r["폴더"]) / safe_name(r["학교명"]) if r["폴더"] \
            else base_dir / safe_name(r["학교명"])
        p = folder / sub / r["파일명"]
        if not p.exists():
            missing += 1
            continue
        bad, why = year_check(p, p.name)
        extra = [x for x in (r["비고"] or "").split("; ")
                 if x and not x.startswith(("본문 연도", "파일명 연도", "본문 미확인"))]
        new_st = ST_YEAR_MISMATCH if bad else (ST_EXIST if r["상태"] == ST_EXIST else ST_OK)
        new_note = "; ".join([x for x in [why] if x] + extra)
        if (new_st, new_note) != (r["상태"], r["비고"]):
            r["상태"], r["비고"] = new_st, new_note
            changed += 1
    manifest.save()
    return changed, missing


# ---------------------------------------------------------------- main
def launch(p, headed, channel):
    kw = {"headless": not headed}
    if channel and channel != "chromium":
        try:
            return p.chromium.launch(channel=channel, **kw)
        except Exception as ex:
            log(f"'{channel}' 실행 실패, 내장 chromium으로 바꿉니다: {str(ex).splitlines()[0]}")
    exe = os.environ.get("PW_CHROMIUM_PATH")
    if exe:
        kw["executable_path"] = exe
    return p.chromium.launch(**kw)


def main():
    ap = argparse.ArgumentParser(description="학교알리미 2026 공시(2-가, 4-가) 첨부 수집")
    ap.add_argument("xlsx", help="_수집체크표_전국시험수집.xlsx 경로")
    ap.add_argument("--sheet", default="수집현황", help="탭 이름 (기본: 수집현황)")
    ap.add_argument("--limit", type=int, default=0, help="앞에서부터 N개 학교만 (시험용)")
    ap.add_argument("--school", default="", help="학교명(F열) 일부가 들어간 학교만")
    ap.add_argument("--folder", nargs="*", default=[],
                    help="E열 폴더가 이 글자로 시작하는 학교만 (예: --folder 01 02 → 서울, 부산)")
    ap.add_argument("--redo", action="store_true", help="이미 끝난 학교도 다시 처리")
    ap.add_argument("--dry-run", action="store_true", help="받지 않고 목록만 manifest에 기록")
    ap.add_argument("--headed", action="store_true", help="브라우저 창을 띄워서 실행")
    ap.add_argument("--channel", default="chrome", help="chrome(설치된 크롬, 기본) / msedge / chromium")
    ap.add_argument("--no-fill", action="store_true", help="체크표 G~K열을 채우지 않음")
    ap.add_argument("--recheck", action="store_true",
                    help="접속 없이 받아 둔 파일로 본문 연도 판정을 다시 하고 체크표 G~K열을 고침")
    ap.add_argument("--fill-only", action="store_true",
                    help="수집은 하지 않고 manifest.csv 내용으로 체크표 G~K열만 채움")
    args = ap.parse_args()

    xlsx = Path(args.xlsx).resolve()
    if not xlsx.exists():
        sys.exit(f"파일이 없습니다: {xlsx}")
    base_dir = xlsx.parent
    schools = read_checklist(xlsx, args.sheet)
    if args.school:
        schools = [s for s in schools if args.school in s["school"]]
    if args.folder:
        schools = [s for s in schools if any(s["folder"].startswith(f) for f in args.folder)]
    log(f"체크표에서 학교 {len(schools)}곳을 읽었습니다.")

    manifest = Manifest(base_dir / "manifest.csv")
    progress = Progress(base_dir / "manifest_progress.json")

    if args.recheck:
        ch, miss = recheck(manifest, base_dir)
        log(f"연도 판정 다시: {ch}행 바뀜" + (f", 파일 없음 {miss}행" if miss else ""))
        args.fill_only = True
    if args.fill_only:
        n = fill_checklist(xlsx, args.sheet, manifest.rows)
        log(f"체크표 G~K열: 학교 {n}곳 반영" if n >= 0 else "저장 실패: 체크표를 닫고 다시 실행하세요.")
        return

    todo = [s for s in schools if args.redo or args.dry_run or not progress.is_done(s["shl"])]
    skipped = len(schools) - len(todo)
    if args.limit:
        todo = todo[: args.limit]
    log(f"이미 끝난 학교 {skipped}곳 건너뜀, 이번에 처리 {len(todo)}곳")

    with sync_playwright() as p:
        browser = launch(p, args.headed, args.channel)
        ctx = browser.new_context(accept_downloads=True, locale="ko-KR",
                                  viewport={"width": 1400, "height": 1000})
        page = ctx.new_page()
        page.set_default_timeout(60000)
        for n, s in enumerate(todo, 1):
            log(f"[{n}/{len(todo)}] {s['folder']} / {s['school']}  ({s['shl']})")
            rows = None
            for attempt in (1, 2):
                try:
                    rows = process_school(page, s, base_dir, dry_run=args.dry_run)
                    break
                except Exception as ex:
                    log(f"   오류({attempt}회): {str(ex).splitlines()[0]}")
                    try:
                        page.close()
                    except Exception:
                        pass
                    page = ctx.new_page()
                    page.set_default_timeout(60000)
                    time.sleep(5)
            if rows is None:
                rows = [{"폴더": s["folder"], "학교명": s["school"], "SHL_IDF_CD": s["shl"],
                         "항목": "", "학기": "", "공시 차수": "", "파일명": "", "크기": "",
                         "상태": ST_FAIL, "비고": "학교 화면 처리 실패"}]
            manifest.replace_school(s["shl"], rows)
            sts = [r["상태"] for r in rows]
            if not args.dry_run and ST_FAIL not in sts:
                progress.mark(s["shl"], s["school"])
            if not args.dry_run and not args.no_fill:
                fill_checklist(xlsx, args.sheet, manifest.rows)
            summary = {k: sts.count(k) for k in dict.fromkeys(sts)}
            log(f"   → {summary}")
        browser.close()
    log(f"끝. 기록: {base_dir / 'manifest.csv'}")


if __name__ == "__main__":
    main()
