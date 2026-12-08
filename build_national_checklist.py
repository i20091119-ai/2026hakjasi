# -*- coding: utf-8 -*-
"""
학교알리미 전국학교현황에서 초등학교 목록(분교 포함)을 모아
_수집체크표_전국시험수집.xlsx 와 같은 형식의 전국 체크표를 만든다.

  python build_national_checklist.py <시험수집 체크표.xlsx> <새 체크표.xlsx> [--exclude 경상남도]

- 시험수집 체크표를 서식 틀로 쓴다(안내·수집현황·집계 탭, 노란 입력칸, Y 드롭다운).
- E열 폴더 이름은 시험수집과 같은 규칙(예: 01 서울 서초구)이라 이미 받은 학교와 폴더가 겹친다.
- M열 '시험수집'에 412교 포함 여부(Y)를 적는다. G~K열 값은 시험수집 체크표에서 옮긴다.
"""
import argparse
import copy
import random
import re
import sys
import time
from pathlib import Path

import openpyxl
from openpyxl.worksheet.datavalidation import DataValidation
from playwright.sync_api import sync_playwright

URL = "https://www.schoolinfo.go.kr/ei/ss/pneiss_a08_s0.do"
SCHOOL_URL = "https://www.schoolinfo.go.kr/ei/ss/Pneiss_b01_s0.do?SHL_IDF_CD={}"

# 시험수집 체크표와 같은 번호·약칭 (경남은 기본 제외)
SIDO = [
    ("서울특별시", "01", "서울"), ("부산광역시", "02", "부산"), ("대구광역시", "03", "대구"),
    ("인천광역시", "04", "인천"), ("대전광역시", "05", "대전"), ("울산광역시", "06", "울산"),
    ("세종특별자치시", "07", "세종"), ("경기도", "08", "경기"), ("강원특별자치도", "09", "강원"),
    ("충청북도", "10", "충북"), ("충청남도", "11", "충남"), ("전북특별자치도", "12", "전북"),
    ("전남광주통합특별시", "13", "전남광주"), ("경상북도", "14", "경북"), ("제주특별자치도", "15", "제주"),
    ("경상남도", "16", "경남"),
]


def log(*a):
    print(*a, flush=True)


def pause():
    time.sleep(random.uniform(2.0, 3.0))


def short_name(name):
    return name.replace("초등학교", "초")


def collect(exclude, headed=False, exe=None):
    rows, seen = [], set()
    with sync_playwright() as p:
        kw = {"headless": not headed}
        if exe:
            kw["executable_path"] = exe
        b = p.chromium.launch(**kw)
        pg = b.new_page(viewport={"width": 1400, "height": 1000})
        pg.set_default_timeout(60000)
        pg.goto(URL, wait_until="domcontentloaded")
        sido_opts = pg.eval_on_selector_all("#sidoCode option", "els=>els.map(e=>[e.value,e.innerText.trim()])")
        sido_code = {t: v for v, t in sido_opts if v}
        for sido, no, abbr in SIDO:
            if sido in exclude:
                continue
            if sido not in sido_code:
                log(f"!! 시도 '{sido}'가 화면에 없습니다: {list(sido_code)}")
                continue
            pause()
            pg.goto(URL, wait_until="domcontentloaded")
            pg.select_option("#sidoCode", sido_code[sido])
            pg.wait_for_timeout(500)
            gus = pg.eval_on_selector_all("#sigunguCode option", "els=>els.map(e=>[e.value,e.innerText.trim()])")
            gus = [g for g in gus if g[0]] or [("", sido)]
            for gcode, gname in gus:
                pause()
                pg.goto(URL, wait_until="domcontentloaded")
                pg.select_option("#sidoCode", sido_code[sido])
                pg.wait_for_timeout(300)
                if gcode:
                    pg.select_option("#sigunguCode", gcode)
                with pg.expect_navigation(wait_until="domcontentloaded"):
                    pg.click("#frm input[type=submit]")
                got_sido = pg.eval_on_selector("#sidoCode", "e=>e.value")
                got_gu = pg.eval_on_selector("#sigunguCode", "e=>e.value")
                if got_sido != sido_code[sido] or (gcode and got_gu != gcode):
                    raise RuntimeError(f"검색 조건이 바뀜: {sido} {gname} -> {got_sido} {got_gu}")
                schools = pg.evaluate("""() => {
                    const h = [...document.querySelectorAll('h3.tabtt')].find(x => x.innerText.trim() === '초등학교');
                    if (!h) return [];
                    const ul = h.parentElement.querySelector('ul.link_list');
                    return ul ? [...ul.querySelectorAll('a')].map(a => [a.innerText.trim(), a.getAttribute('href')]) : [];
                }""")
                n = 0
                for name, href in schools:
                    m = re.search(r"searchSchul\('([^']+)'\)", href or "")
                    if not m or m.group(1) in seen:
                        continue
                    seen.add(m.group(1))
                    gu_label = "" if sido == "세종특별자치시" else gname
                    rows.append({"sido": sido, "gu": gname, "name": name, "shl": m.group(1),
                                 "folder": f"{no} {abbr}" + (f" {gu_label}" if gu_label else "")})
                    n += 1
                log(f"{sido} {gname}: {n}교 (누적 {len(rows)})")
        b.close()
    return rows


def build(template: Path, out: Path, rows):
    wb = openpyxl.load_workbook(template)
    ws = wb["수집현황"]
    old = {}
    for r in range(2, ws.max_row + 1):
        f = ws.cell(r, 12).value or ""
        m = re.search(r"SHL_IDF_CD=([0-9a-fA-F-]{36})", str(f))
        if m:
            old[m.group(1)] = [ws.cell(r, c).value for c in range(7, 12)]
    style_row = [copy.copy(ws.cell(2, c)._style) for c in range(1, 13)]
    link_font = copy.copy(ws.cell(2, 12).font)
    ws.delete_rows(2, ws.max_row)
    ws.data_validations.dataValidation = []

    # 같은 폴더 안 학교 폴더명 중복 방지
    used = {}
    for i, s in enumerate(rows, 1):
        r = i + 1
        f = short_name(s["name"])
        key = (s["folder"], f)
        if key in used:
            f = f"{f}_{s['shl'][:4]}"
        used[(s["folder"], f)] = 1
        vals = [i, s["sido"], "세종특별자치시" if s["sido"] == "세종특별자치시" else s["gu"], s["name"],
                s["folder"], f] + (old.get(s["shl"]) or [None] * 5) + \
               [f'=HYPERLINK("{SCHOOL_URL.format(s["shl"])}","열기")']
        for c, v in enumerate(vals, 1):
            cell = ws.cell(r, c, v)
            cell._style = copy.copy(style_row[c - 1])
        ws.cell(r, 12).font = link_font
        ws.cell(r, 13, "Y" if s["shl"] in old else None)
    ws.cell(1, 13, "시험수집")
    ws.cell(1, 13)._style = copy.copy(ws.cell(1, 12)._style)
    ws.column_dimensions["M"].width = 10
    last = len(rows) + 1
    dv = DataValidation(type="list", formula1='"Y"', allow_blank=True)
    dv.add(f"G2:G{last}")
    dv.add(f"H2:H{last}")
    dv.add(f"J2:J{last}")
    ws.add_data_validation(dv)
    ws.auto_filter.ref = f"A1:M{last}"

    # 집계 탭: 폴더별 행 다시 만들기
    ag = wb["집계"]
    head_style = [copy.copy(ag.cell(2, c)._style) for c in range(1, 8)]
    sum_style = [copy.copy(ag.cell(17, c)._style) for c in range(1, 8)]
    ag.delete_rows(2, ag.max_row)
    folders = list(dict.fromkeys(s["folder"] for s in rows))
    rng = lambda col: f"수집현황!${col}$2:${col}${last}"
    for i, fo in enumerate(folders):
        r = i + 2
        vals = [fo, f"=COUNTIF({rng('E')},A{r})",
                f'=COUNTIFS({rng("E")},A{r},{rng("G")},"Y")',
                f'=COUNTIFS({rng("E")},A{r},{rng("H")},"Y")',
                f'=COUNTIFS({rng("E")},A{r},{rng("G")},"Y",{rng("H")},"Y")',
                f'=COUNTIFS({rng("E")},A{r},{rng("J")},"Y")',
                f"=IF(B{r}-F{r}=0,0,E{r}/(B{r}-F{r}))"]
        for c, v in enumerate(vals, 1):
            ag.cell(r, c, v)._style = copy.copy(head_style[c - 1])
    r = len(folders) + 2
    vals = ["합계"] + [f"=SUM({col}2:{col}{r - 1})" for col in "BCDEF"] + [f"=IF(B{r}-F{r}=0,0,E{r}/(B{r}-F{r}))"]
    for c, v in enumerate(vals, 1):
        ag.cell(r, c, v)._style = copy.copy(sum_style[c - 1])
    ag.cell(r + 1, 1, "진행률 분모: 학교 수 − 2026 공시 없음")

    # 안내 탭
    gi = wb["안내"]
    gi["A1"] = "2026 학교자율시간 전국 초등학교 수집 체크표"
    gi["A3"] = "목적: 전국 초등학교(분교장 포함, 경남 제외)의 학교교육과정·평가계획 수집."
    gi["A4"] = (f"선정: 학교알리미 전국학교현황의 초등학교 전체 {len(rows)}교(경남은 수집 완료로 제외). "
                "M열 '시험수집'=Y는 412교 시험수집 대상.")
    gi["A5"] = (f"학교 목록 출처: 학교알리미 전국학교현황({time.strftime('%Y-%m-%d')} 조회). "
                "2026년 4월 정시공시 기준 확정 목록 아님 → 2026 공시가 없는 학교는 J열에 표시.")
    wb.save(out)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("template")
    ap.add_argument("out")
    ap.add_argument("--exclude", nargs="*", default=["경상남도"])
    ap.add_argument("--headed", action="store_true")
    ap.add_argument("--chromium-path", default=None)
    a = ap.parse_args()
    rows = collect(set(a.exclude), a.headed, a.chromium_path)
    build(Path(a.template), Path(a.out), rows)
    log(f"완료: {len(rows)}교 → {a.out}")


if __name__ == "__main__":
    main()
