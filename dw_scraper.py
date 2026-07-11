"""
Detailing World 스레드 스크래퍼
urls.txt 에 URL 목록을 넣고 실행하면 결과를 엑셀로 저장합니다.
"""

import time
import re
from datetime import datetime
from pathlib import Path
from playwright.sync_api import sync_playwright
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


# ── 설정 ──────────────────────────────────────────────────────
URLS_FILE   = "urls.txt"          # URL 목록 파일
OUTPUT_FILE = "dw_results.xlsx"   # 출력 엑셀 파일
MAX_PAGES   = 5                   # 스레드 당 최대 페이지 수 (댓글이 많은 경우)
HEADLESS    = True                # False 로 바꾸면 브라우저 창이 보임
DELAY       = 2.0                 # 페이지 간 딜레이 (초) — 서버 부하 방지
# ──────────────────────────────────────────────────────────────


def load_urls(path: str) -> list[str]:
    p = Path(path)
    if not p.exists():
        print(f"[오류] {path} 파일이 없습니다.")
        return []
    lines = [l.strip() for l in p.read_text(encoding="utf-8").splitlines()]
    return [l for l in lines if l.startswith("http")]


def clean_text(text: str) -> str:
    if not text:
        return ""
    text = re.sub(r"\s+", " ", text)
    return text.strip()


def scrape_thread(page, url: str) -> dict:
    """스레드 한 개를 긁어서 dict 반환"""
    result = {
        "url":        url,
        "title":      "",
        "posts":      [],   # [{"author", "date", "content", "post_num"}]
        "error":      "",
    }

    try:
        page.goto(url, wait_until="domcontentloaded", timeout=30000)
        time.sleep(1.5)

        # ── 제목 ──
        title_el = page.query_selector("h1.p-title-value")
        if title_el:
            result["title"] = clean_text(title_el.inner_text())

        current_url = url
        page_num = 0

        while page_num < MAX_PAGES:
            page_num += 1
            print(f"  └ 페이지 {page_num} 파싱 중... ({current_url})")

            # ── 게시글 파싱 ──
            articles = page.query_selector_all("article.message")
            for art in articles:
                # 작성자
                author_el = art.query_selector("a.username, span.username")
                author = clean_text(author_el.inner_text()) if author_el else "Unknown"

                # 날짜
                date_el = art.query_selector("time")
                date_str = date_el.get_attribute("datetime") if date_el else ""
                if date_str:
                    try:
                        dt = datetime.fromisoformat(date_str.replace("Z", "+00:00"))
                        date_str = dt.strftime("%Y-%m-%d %H:%M")
                    except Exception:
                        pass

                # 본문 — 인용 제외하고 실제 내용만
                body_el = art.query_selector(".message-body .bbWrapper")
                content = ""
                if body_el:
                    # 인용(blockquote) 제거
                    for bq in body_el.query_selector_all("blockquote"):
                        bq.evaluate("el => el.remove()")
                    content = clean_text(body_el.inner_text())

                # 게시글 번호 (data-content 속성)
                post_num = art.get_attribute("data-content") or ""

                result["posts"].append({
                    "author":   author,
                    "date":     date_str,
                    "content":  content,
                    "post_num": post_num,
                })

            # ── 다음 페이지 확인 ──
            next_btn = page.query_selector("a.pageNav-jump--next")
            if not next_btn:
                break

            next_url = next_btn.get_attribute("href")
            if not next_url:
                break
            if not next_url.startswith("http"):
                next_url = "https://www.detailingworld.co.uk" + next_url

            current_url = next_url
            page.goto(current_url, wait_until="domcontentloaded", timeout=30000)
            time.sleep(DELAY)

    except Exception as e:
        result["error"] = str(e)
        print(f"  [오류] {e}")

    return result


def build_excel(all_results: list[dict], output_path: str):
    wb = openpyxl.Workbook()

    # ── 색상 ──
    HEADER_FILL  = PatternFill("solid", fgColor="1A1A2E")   # 진한 네이비
    SUB_FILL     = PatternFill("solid", fgColor="16213E")
    ROW_FILL_A   = PatternFill("solid", fgColor="F8F9FA")
    ROW_FILL_B   = PatternFill("solid", fgColor="FFFFFF")
    ACCENT_FILL  = PatternFill("solid", fgColor="E94560")   # 레드 액센트

    HEADER_FONT  = Font(name="Arial", bold=True, color="FFFFFF", size=11)
    TITLE_FONT   = Font(name="Arial", bold=True, color="FFFFFF", size=13)
    BODY_FONT    = Font(name="Arial", size=10)
    LINK_FONT    = Font(name="Arial", size=10, color="0563C1", underline="single")

    thin = Side(style="thin", color="DDDDDD")
    BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)

    wrap_align  = Alignment(wrap_text=True, vertical="top")
    center_align = Alignment(horizontal="center", vertical="center", wrap_text=True)

    # ════════════════════════════════════════
    # 시트 1: 요약 (스레드별 통계)
    # ════════════════════════════════════════
    ws_summary = wb.active
    ws_summary.title = "📋 요약"
    ws_summary.sheet_view.showGridLines = False

    # 타이틀 행
    ws_summary.merge_cells("A1:F1")
    tc = ws_summary["A1"]
    tc.value = "🔍 Detailing World 수집 결과 요약"
    tc.font  = Font(name="Arial", bold=True, color="FFFFFF", size=14)
    tc.fill  = HEADER_FILL
    tc.alignment = center_align
    ws_summary.row_dimensions[1].height = 36

    # 생성일
    ws_summary.merge_cells("A2:F2")
    dc = ws_summary["A2"]
    dc.value = f"수집일시: {datetime.now().strftime('%Y-%m-%d %H:%M')}"
    dc.font  = Font(name="Arial", size=9, color="AAAAAA")
    dc.fill  = SUB_FILL
    dc.alignment = center_align
    ws_summary.row_dimensions[2].height = 20

    # 헤더
    headers = ["#", "스레드 제목", "URL", "게시글 수", "수집 상태", "첫 게시일"]
    ws_summary.row_dimensions[3].height = 28
    for col, h in enumerate(headers, 1):
        cell = ws_summary.cell(row=3, column=col, value=h)
        cell.font   = HEADER_FONT
        cell.fill   = PatternFill("solid", fgColor="0F3460")
        cell.alignment = center_align
        cell.border = BORDER

    for i, res in enumerate(all_results, 1):
        row = i + 3
        status = "✅ 성공" if not res["error"] else f"❌ {res['error'][:40]}"
        first_date = res["posts"][0]["date"] if res["posts"] else ""

        vals = [i, res["title"] or "(제목 없음)", res["url"],
                len(res["posts"]), status, first_date]
        fill = ROW_FILL_A if i % 2 == 0 else ROW_FILL_B

        for col, v in enumerate(vals, 1):
            cell = ws_summary.cell(row=row, column=col, value=v)
            cell.fill   = fill
            cell.border = BORDER
            cell.alignment = Alignment(vertical="top", wrap_text=(col in [2, 3]))
            if col == 3:
                cell.font = LINK_FONT
            elif col == 5 and "❌" in str(v):
                cell.font = Font(name="Arial", size=10, color="CC0000")
            else:
                cell.font = BODY_FONT
        ws_summary.row_dimensions[row].height = 30

    # 열 너비
    col_widths = [5, 50, 55, 12, 15, 18]
    for col, w in enumerate(col_widths, 1):
        ws_summary.column_dimensions[get_column_letter(col)].width = w

    # ════════════════════════════════════════
    # 시트 2~N: 스레드별 상세 내용
    # ════════════════════════════════════════
    for idx, res in enumerate(all_results, 1):
        safe_title = re.sub(r'[\\/*?:\[\]]', '', res["title"] or f"Thread{idx}")[:28]
        sheet_name = f"{idx}. {safe_title}"
        ws = wb.create_sheet(title=sheet_name)
        ws.sheet_view.showGridLines = False

        # 스레드 제목 행
        ws.merge_cells("A1:E1")
        t = ws["A1"]
        t.value = res["title"] or "(제목 없음)"
        t.font  = TITLE_FONT
        t.fill  = HEADER_FILL
        t.alignment = center_align
        ws.row_dimensions[1].height = 36

        # URL 행
        ws.merge_cells("A2:E2")
        u = ws["A2"]
        u.value = res["url"]
        u.font  = Font(name="Arial", size=9, color="90CAF9", underline="single")
        u.fill  = SUB_FILL
        u.alignment = center_align
        ws.row_dimensions[2].height = 18

        # 통계 행
        ws.merge_cells("A3:E3")
        s = ws["A3"]
        s.value = f"총 댓글: {len(res['posts'])}개  |  수집일: {datetime.now().strftime('%Y-%m-%d')}"
        s.font  = Font(name="Arial", size=9, color="AAAAAA")
        s.fill  = PatternFill("solid", fgColor="0D1B2A")
        s.alignment = center_align
        ws.row_dimensions[3].height = 16

        # 컬럼 헤더
        post_headers = ["#", "작성자", "날짜", "게시글 번호", "내용"]
        ws.row_dimensions[4].height = 26
        for col, h in enumerate(post_headers, 1):
            cell = ws.cell(row=4, column=col, value=h)
            cell.font   = HEADER_FONT
            cell.fill   = PatternFill("solid", fgColor="0F3460")
            cell.alignment = center_align
            cell.border = BORDER

        # 게시글 행
        for pi, post in enumerate(res["posts"], 1):
            row = pi + 4
            vals = [pi, post["author"], post["date"], post["post_num"], post["content"]]
            fill = ROW_FILL_A if pi % 2 == 0 else ROW_FILL_B

            for col, v in enumerate(vals, 1):
                cell = ws.cell(row=row, column=col, value=v)
                cell.fill   = fill
                cell.border = BORDER
                cell.font   = BODY_FONT
                if col == 5:
                    cell.alignment = Alignment(wrap_text=True, vertical="top")
                else:
                    cell.alignment = Alignment(vertical="top", horizontal="center")

            # 내용 길이에 따라 행 높이 자동 조정
            content_len = len(post["content"])
            row_h = min(max(30, content_len // 6), 200)
            ws.row_dimensions[row].height = row_h

        # 열 너비
        ws.column_dimensions["A"].width = 5
        ws.column_dimensions["B"].width = 18
        ws.column_dimensions["C"].width = 18
        ws.column_dimensions["D"].width = 16
        ws.column_dimensions["E"].width = 90

    # 요약 시트 맨 앞으로
    wb.move_sheet("📋 요약", offset=-len(wb.sheetnames))

    wb.save(output_path)
    print(f"\n✅ 저장 완료: {output_path}")


def main():
    urls = load_urls(URLS_FILE)
    if not urls:
        print("URLs가 없습니다. urls.txt 를 확인해주세요.")
        return

    print(f"총 {len(urls)}개 URL 처리 시작\n")
    all_results = []

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=HEADLESS)
        ctx = browser.new_context(
            user_agent=(
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/124.0.0.0 Safari/537.36"
            ),
            viewport={"width": 1280, "height": 900},
        )
        page = ctx.new_page()

        for i, url in enumerate(urls, 1):
            print(f"[{i}/{len(urls)}] {url}")
            res = scrape_thread(page, url)
            all_results.append(res)
            print(f"  → 게시글 {len(res['posts'])}개 수집")
            if i < len(urls):
                time.sleep(DELAY)

        browser.close()

    build_excel(all_results, OUTPUT_FILE)


if __name__ == "__main__":
    main()
