import time
import re
from datetime import datetime
from playwright.sync_api import sync_playwright
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

KEYWORD     = "shampoo"
MAX_THREADS = 20
MAX_PAGES   = 3
HEADLESS    = False
DELAY       = 3.0
OUTPUT_FILE = "dw_results.xlsx"

def clean_text(text):
    if not text:
        return ""
    return re.sub(r"\s+", " ", text).strip()

def get_thread_urls(page, keyword, max_threads):
    urls = []
    search_url = f"https://www.detailingworld.co.uk/search/?q={keyword}&c[showFilter]=visibleOnly&o=relevance"
    print(f"\n검색 중: {keyword}")
    page.goto(search_url, wait_until="domcontentloaded", timeout=30000)
    time.sleep(2)
    page_num = 0
    while len(urls) < max_threads:
        page_num += 1
        print(f"  검색결과 {page_num}페이지... (현재 {len(urls)}개)")
        items = page.query_selector_all("li.block-row, div.contentRow")
        for item in items:
            if len(urls) >= max_threads:
                break
            link = item.query_selector("a[href*='/threads/']")
            if not link:
                continue
            href = link.get_attribute("href") or ""
            title = clean_text(link.inner_text())
            if not href or not title:
                continue
            if not href.startswith("http"):
                href = "https://www.detailingworld.co.uk" + href
            if any(u["url"] == href for u in urls):
                continue
            urls.append({"url": href, "title": title})
            print(f"    [{len(urls)}] {title[:50]}")
        if len(urls) >= max_threads:
            break
        next_btn = page.query_selector("a.pageNav-jump--next")
        if not next_btn:
            break
        next_url = next_btn.get_attribute("href") or ""
        if not next_url.startswith("http"):
            next_url = "https://www.detailingworld.co.uk" + next_url
        page.goto(next_url, wait_until="domcontentloaded", timeout=60000)
        time.sleep(DELAY)
    print(f"\n총 {len(urls)}개 수집 완료")
    return urls

def scrape_thread(page, url, title):
    result = {"url": url, "title": title, "posts": [], "error": ""}
    try:
        page.goto(url, wait_until="domcontentloaded", timeout=60000)
        time.sleep(1.5)
        page_num = 0
        while page_num < MAX_PAGES:
            page_num += 1
            articles = page.query_selector_all("article.message")
            for art in articles:
                author_el = art.query_selector("a.username, span.username")
                author = clean_text(author_el.inner_text()) if author_el else "Unknown"
                date_el = art.query_selector("time")
                date_str = date_el.get_attribute("datetime") if date_el else ""
                if date_str:
                    try:
                        dt = datetime.fromisoformat(date_str.replace("Z", "+00:00"))
                        date_str = dt.strftime("%Y-%m-%d %H:%M")
                    except:
                        pass
                body_el = art.query_selector(".message-body .bbWrapper")
                content = ""
                if body_el:
                    for bq in body_el.query_selector_all("blockquote"):
                        bq.evaluate("el => el.remove()")
                    content = clean_text(body_el.inner_text())
                if content:
                    result["posts"].append({"author": author, "date": date_str, "content": content})
            next_btn = page.query_selector("a.pageNav-jump--next")
            if not next_btn:
                break
            next_url = next_btn.get_attribute("href") or ""
            if not next_url.startswith("http"):
                next_url = "https://www.detailingworld.co.uk" + next_url
            page.goto(next_url, wait_until="domcontentloaded", timeout=60000)
            time.sleep(DELAY)
    except Exception as e:
        result["error"] = str(e)
    return result

def build_excel(all_results, keyword, output_path):
    wb = openpyxl.Workbook()
    HEADER_FILL = PatternFill("solid", fgColor="1A1A2E")
    SUB_FILL = PatternFill("solid", fgColor="16213E")
    ROW_A = PatternFill("solid", fgColor="F8F9FA")
    ROW_B = PatternFill("solid", fgColor="FFFFFF")
    HEADER_FONT = Font(name="Arial", bold=True, color="FFFFFF", size=11)
    TITLE_FONT = Font(name="Arial", bold=True, color="FFFFFF", size=13)
    BODY_FONT = Font(name="Arial", size=10)
    LINK_FONT = Font(name="Arial", size=10, color="0563C1", underline="single")
    thin = Side(style="thin", color="DDDDDD")
    BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws = wb.active
    ws.title = "요약"
    ws.sheet_view.showGridLines = False
    ws.merge_cells("A1:F1")
    c = ws["A1"]
    c.value = f"DW 수집 결과 — 키워드: {keyword}"
    c.font = Font(name="Arial", bold=True, color="FFFFFF", size=14)
    c.fill = HEADER_FILL
    c.alignment = center
    ws.row_dimensions[1].height = 36
    ws.merge_cells("A2:F2")
    d = ws["A2"]
    d.value = f"수집일시: {datetime.now().strftime('%Y-%m-%d %H:%M')}  |  총 {len(all_results)}개 스레드"
    d.font = Font(name="Arial", size=9, color="AAAAAA")
    d.fill = SUB_FILL
    d.alignment = center
    ws.row_dimensions[2].height = 20
    headers = ["#", "스레드 제목", "URL", "게시글 수", "상태", "첫 게시일"]
    ws.row_dimensions[3].height = 28
    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=3, column=col, value=h)
        cell.font = HEADER_FONT
        cell.fill = PatternFill("solid", fgColor="0F3460")
        cell.alignment = center
        cell.border = BORDER
    for i, res in enumerate(all_results, 1):
        row = i + 3
        status = "성공" if not res["error"] else "오류"
        first_date = res["posts"][0]["date"] if res["posts"] else ""
        vals = [i, res["title"], res["url"], len(res["posts"]), status, first_date]
        fill = ROW_A if i % 2 == 0 else ROW_B
        for col, v in enumerate(vals, 1):
            cell = ws.cell(row=row, column=col, value=v)
            cell.fill = fill
            cell.border = BORDER
            cell.font = LINK_FONT if col == 3 else BODY_FONT
            cell.alignment = Alignment(vertical="top", wrap_text=(col in [2, 3]))
        ws.row_dimensions[row].height = 28
    for col, w in enumerate([5, 50, 55, 10, 10, 18], 1):
        ws.column_dimensions[get_column_letter(col)].width = w
    for idx, res in enumerate(all_results, 1):
        safe = re.sub(r'[\\/*?:\[\]]', '', res["title"])[:28]
        ws2 = wb.create_sheet(title=f"{idx}. {safe}")
        ws2.sheet_view.showGridLines = False
        ws2.merge_cells("A1:D1")
        t = ws2["A1"]
        t.value = res["title"]
        t.font = TITLE_FONT
        t.fill = HEADER_FILL
        t.alignment = center
        ws2.row_dimensions[1].height = 36
        ws2.merge_cells("A2:D2")
        u = ws2["A2"]
        u.value = res["url"]
        u.font = Font(name="Arial", size=9, color="90CAF9", underline="single")
        u.fill = SUB_FILL
        u.alignment = center
        ws2.row_dimensions[2].height = 18
        post_headers = ["#", "작성자", "날짜", "내용"]
        ws2.row_dimensions[3].height = 26
        for col, h in enumerate(post_headers, 1):
            cell = ws2.cell(row=3, column=col, value=h)
            cell.font = HEADER_FONT
            cell.fill = PatternFill("solid", fgColor="0F3460")
            cell.alignment = center
            cell.border = BORDER
        for pi, post in enumerate(res["posts"], 1):
            row = pi + 3
            vals = [pi, post["author"], post["date"], post["content"]]
            fill = ROW_A if pi % 2 == 0 else ROW_B
            for col, v in enumerate(vals, 1):
                cell = ws2.cell(row=row, column=col, value=v)
                cell.fill = fill
                cell.border = BORDER
                cell.font = BODY_FONT
                cell.alignment = Alignment(wrap_text=True, vertical="top", horizontal="center" if col < 4 else "left")
            ws2.row_dimensions[row].height = min(max(28, len(post["content"]) // 6), 200)
        ws2.column_dimensions["A"].width = 5
        ws2.column_dimensions["B"].width = 18
        ws2.column_dimensions["C"].width = 18
        ws2.column_dimensions["D"].width = 90
    wb.save(output_path)
    print(f"\n엑셀 저장 완료: {output_path}")

def main():
    print("=" * 50)
    print(" Detailing World 자동 수집기 v2")
    print("=" * 50)
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=HEADLESS)
        ctx = browser.new_context(
            user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
            viewport={"width": 1280, "height": 900},
        )
        page = ctx.new_page()
        thread_list = get_thread_urls(page, KEYWORD, MAX_THREADS)
        all_results = []
        for i, t in enumerate(thread_list, 1):
            print(f"[{i}/{len(thread_list)}] {t['title'][:50]}")
            res = scrape_thread(page, t["url"], t["title"])
            all_results.append(res)
            print(f"  -> 댓글 {len(res['posts'])}개 수집")
            time.sleep(DELAY)
        browser.close()
    build_excel(all_results, KEYWORD, OUTPUT_FILE)

if __name__ == "__main__":
    main()