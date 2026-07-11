"""
Detailing World 인사이트 분석기
titles.txt 에 스레드 제목 입력 → Claude API로 검색+분석 → HTML 대시보드 + 엑셀 저장
"""

import sys
import io
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding='utf-8', errors='replace')

import json
import time
import re
import os
from datetime import datetime
from pathlib import Path
import anthropic
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ── 설정 ──────────────────────────────────────────────────────
API_KEY      = os.environ.get("ANTHROPIC_API_KEY", "")
TITLES_FILE  = "titles.txt"            # 제목 목록 파일
MAX_TITLES   = 40                      # 최대 처리 수
DELAY        = 2.0                     # API 호출 간 딜레이
OUTPUT_DIR   = "output"               # 결과 저장 폴더
# ──────────────────────────────────────────────────────────────

SYSTEM_PROMPT = """You are an expert automotive detailing product analyst.
When given a forum thread title from Detailing World (UK), you will:
1. Search the web for that specific thread content
2. Analyze the discussion
3. Return a JSON object with this exact structure (no other text):

{
  "title": "original thread title",
  "found": true/false,
  "url": "url if found, empty string if not",
  "main_topic": "main topic in Korean (2-3 sentences)",
  "brands_mentioned": [{"name": "brand name", "count": number, "sentiment": "positive/negative/neutral"}],
  "user_requirements": ["requirement 1 in Korean", "requirement 2 in Korean"],
  "complaints": ["complaint 1 in Korean", "complaint 2 in Korean"],
  "top_products": [{"product": "product name", "reason": "reason in Korean"}],
  "keywords": ["keyword1", "keyword2", "keyword3"],
  "category": "one of: Pure샴푸/SiO2샴푸/산성샴푸/폼건세차/일반추천/비교리뷰/기타",
  "cross_industry_tech": ["any non-automotive technology mentioned, empty array if none"],
  "insight": "2-3 sentence product development insight in Korean",
  "importance_score": 1-10
}"""


def load_titles(path: str) -> list[str]:
    p = Path(path)
    if not p.exists():
        print(f"[오류] {path} 파일이 없습니다.")
        return []
    lines = [l.strip() for l in p.read_text(encoding="utf-8").splitlines()]
    return [l for l in lines if l][:MAX_TITLES]


def analyze_title(client, title: str, idx: int, total: int) -> dict:
    print(f"  [{idx}/{total}] 분석 중: {title[:50]}")
    try:
        response = client.messages.create(
            model="claude-sonnet-4-6",
            max_tokens=1500,
            tools=[{"type": "web_search_20250305", "name": "web_search"}],
            system=SYSTEM_PROMPT,
            messages=[{
                "role": "user",
                "content": f'Search for and analyze this Detailing World forum thread: "{title}"\nSite: detailingworld.co.uk'
            }]
        )
        text = ""
        for block in response.content:
            if block.type == "text":
                text += block.text

        clean = re.sub(r"```json|```", "", text).strip()
        start = clean.find("{")
        end = clean.rfind("}") + 1
        if start >= 0 and end > start:
            data = json.loads(clean[start:end])
            data["title"] = title
            print(f"    ✅ 완료 (중요도: {data.get('importance_score', '?')}/10)")
            return data
        else:
            raise ValueError("JSON 없음")

    except Exception as e:
        print(f"    ❌ 실패: {e}")
        return {
            "title": title, "found": False, "url": "",
            "main_topic": "", "brands_mentioned": [],
            "user_requirements": [], "complaints": [],
            "top_products": [], "keywords": [],
            "category": "기타", "cross_industry_tech": [],
            "insight": f"분석 실패: {str(e)}", "importance_score": 0
        }


def build_excel(results: list[dict], output_path: str):
    wb = openpyxl.Workbook()

    H_FILL = PatternFill("solid", fgColor="0D1117")
    S_FILL = PatternFill("solid", fgColor="161B22")
    A_FILL = PatternFill("solid", fgColor="F0F6FF")
    B_FILL = PatternFill("solid", fgColor="FFFFFF")
    OK_FILL = PatternFill("solid", fgColor="D4EDDA")
    NO_FILL = PatternFill("solid", fgColor="F8D7DA")

    H_FONT = Font(name="Arial", bold=True, color="FFFFFF", size=11)
    T_FONT = Font(name="Arial", bold=True, color="FFFFFF", size=13)
    B_FONT = Font(name="Arial", size=10)
    thin = Side(style="thin", color="E0E0E0")
    BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    wrap = Alignment(wrap_text=True, vertical="top")

    # ── 시트 1: 요약 ──
    ws = wb.active
    ws.title = "📋 요약"
    ws.sheet_view.showGridLines = False

    ws.merge_cells("A1:H1")
    c = ws["A1"]
    c.value = f"🔍 DW 인사이트 분석 결과  |  총 {len(results)}개  |  {datetime.now().strftime('%Y-%m-%d %H:%M')}"
    c.font = T_FONT
    c.fill = H_FILL
    c.alignment = center
    ws.row_dimensions[1].height = 36

    headers = ["#", "스레드 제목", "카테고리", "검색결과", "중요도", "핵심 인사이트", "주요 브랜드", "키워드"]
    ws.row_dimensions[2].height = 28
    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=2, column=col, value=h)
        cell.font = H_FONT
        cell.fill = PatternFill("solid", fgColor="1F6FEB")
        cell.alignment = center
        cell.border = BORDER

    for i, r in enumerate(results, 1):
        row = i + 2
        brands = ", ".join([b["name"] for b in r.get("brands_mentioned", [])[:3]])
        keywords = " | ".join(r.get("keywords", [])[:4])
        status = "✅ 찾음" if r.get("found") else "❌ 못찾음"
        score = r.get("importance_score", 0)

        vals = [i, r["title"], r.get("category","기타"), status, f"{score}/10",
                r.get("insight",""), brands, keywords]
        fill = A_FILL if i % 2 == 0 else B_FILL

        for col, v in enumerate(vals, 1):
            cell = ws.cell(row=row, column=col, value=v)
            cell.border = BORDER
            cell.font = B_FONT
            if col == 4:
                cell.fill = OK_FILL if r.get("found") else NO_FILL
                cell.alignment = center
            elif col in [1, 3, 5]:
                cell.fill = fill
                cell.alignment = center
            else:
                cell.fill = fill
                cell.alignment = wrap
        ws.row_dimensions[row].height = 45

    col_widths = [4, 45, 12, 10, 8, 50, 25, 30]
    for col, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = w

    # ── 시트 2: 상세 분석 ──
    ws2 = wb.create_sheet("🔍 상세 분석")
    ws2.sheet_view.showGridLines = False

    ws2.merge_cells("A1:F1")
    c2 = ws2["A1"]
    c2.value = "스레드별 상세 분석"
    c2.font = T_FONT
    c2.fill = H_FILL
    c2.alignment = center
    ws2.row_dimensions[1].height = 36

    h2 = ["#", "제목", "주요 토픽", "사용자 요구사항", "불만사항", "추천 제품"]
    ws2.row_dimensions[2].height = 28
    for col, h in enumerate(h2, 1):
        cell = ws2.cell(row=2, column=col, value=h)
        cell.font = H_FONT
        cell.fill = PatternFill("solid", fgColor="1F6FEB")
        cell.alignment = center
        cell.border = BORDER

    for i, r in enumerate(results, 1):
        row = i + 2
        reqs = "\n".join([f"• {x}" for x in r.get("user_requirements", [])])
        comps = "\n".join([f"• {x}" for x in r.get("complaints", [])])
        prods = "\n".join([f"• {x['product']}: {x['reason']}" for x in r.get("top_products", [])])
        fill = A_FILL if i % 2 == 0 else B_FILL

        for col, v in enumerate([i, r["title"], r.get("main_topic",""), reqs, comps, prods], 1):
            cell = ws2.cell(row=row, column=col, value=v)
            cell.fill = fill
            cell.border = BORDER
            cell.font = B_FONT
            cell.alignment = center if col == 1 else wrap
        ws2.row_dimensions[row].height = 80

    for col, w in enumerate([4, 40, 35, 35, 30, 35], 1):
        ws2.column_dimensions[get_column_letter(col)].width = w

    # ── 시트 3: 키워드 분류 ──
    ws3 = wb.create_sheet("🏷️ 키워드 분류")
    ws3.sheet_view.showGridLines = False

    ws3.merge_cells("A1:E1")
    c3 = ws3["A1"]
    c3.value = "카테고리별 키워드 분류"
    c3.font = T_FONT
    c3.fill = H_FILL
    c3.alignment = center
    ws3.row_dimensions[1].height = 36

    # 카테고리별 집계
    cat_map = {}
    brand_count = {}
    for r in results:
        cat = r.get("category", "기타")
        if cat not in cat_map:
            cat_map[cat] = []
        cat_map[cat].append(r["title"])
        for b in r.get("brands_mentioned", []):
            name = b["name"]
            brand_count[name] = brand_count.get(name, 0) + b.get("count", 1)

    h3 = ["카테고리", "스레드 수", "스레드 목록", "상위 브랜드", "브랜드 언급수"]
    ws3.row_dimensions[2].height = 28
    for col, h in enumerate(h3, 1):
        cell = ws3.cell(row=2, column=col, value=h)
        cell.font = H_FONT
        cell.fill = PatternFill("solid", fgColor="1F6FEB")
        cell.alignment = center
        cell.border = BORDER

    sorted_brands = sorted(brand_count.items(), key=lambda x: x[1], reverse=True)
    brand_idx = 0

    for i, (cat, titles) in enumerate(cat_map.items(), 1):
        row = i + 2
        fill = A_FILL if i % 2 == 0 else B_FILL
        brand_name = sorted_brands[brand_idx][0] if brand_idx < len(sorted_brands) else ""
        brand_cnt = sorted_brands[brand_idx][1] if brand_idx < len(sorted_brands) else ""
        brand_idx += 1

        for col, v in enumerate([cat, len(titles), "\n".join(titles[:5]), brand_name, brand_cnt], 1):
            cell = ws3.cell(row=row, column=col, value=v)
            cell.fill = fill
            cell.border = BORDER
            cell.font = B_FONT
            cell.alignment = center if col in [1, 2, 4, 5] else wrap
        ws3.row_dimensions[row].height = 60

    for col, w in enumerate([15, 8, 50, 20, 10], 1):
        ws3.column_dimensions[get_column_letter(col)].width = w

    # ── 시트 4: 타산업 기술 ──
    ws4 = wb.create_sheet("🔬 타산업 기술")
    ws4.sheet_view.showGridLines = False

    ws4.merge_cells("A1:D1")
    c4 = ws4["A1"]
    c4.value = "타 산업 기술 언급 현황"
    c4.font = T_FONT
    c4.fill = H_FILL
    c4.alignment = center
    ws4.row_dimensions[1].height = 36

    h4 = ["스레드 제목", "언급된 타산업 기술", "카테고리", "중요도"]
    ws4.row_dimensions[2].height = 28
    for col, h in enumerate(h4, 1):
        cell = ws4.cell(row=2, column=col, value=h)
        cell.font = H_FONT
        cell.fill = PatternFill("solid", fgColor="1F6FEB")
        cell.alignment = center
        cell.border = BORDER

    cross_results = [r for r in results if r.get("cross_industry_tech")]
    if not cross_results:
        ws4.cell(row=3, column=1, value="타산업 기술 언급 없음").font = B_FONT
    else:
        for i, r in enumerate(cross_results, 1):
            row = i + 2
            tech = "\n".join([f"• {t}" for t in r.get("cross_industry_tech", [])])
            fill = A_FILL if i % 2 == 0 else B_FILL
            for col, v in enumerate([r["title"], tech, r.get("category",""), r.get("importance_score","")], 1):
                cell = ws4.cell(row=row, column=col, value=v)
                cell.fill = fill
                cell.border = BORDER
                cell.font = B_FONT
                cell.alignment = wrap if col == 2 else center
            ws4.row_dimensions[row].height = 60

    for col, w in enumerate([45, 40, 15, 8], 1):
        ws4.column_dimensions[get_column_letter(col)].width = w

    wb.save(output_path)
    print(f"\n✅ 엑셀 저장: {output_path}")


def build_dashboard(results: list[dict], output_path: str):
    # 통계
    total = len(results)
    found = sum(1 for r in results if r.get("found"))
    not_found = total - found
    avg_score = round(sum(r.get("importance_score", 0) for r in results) / max(total, 1), 1)

    # 카테고리 집계
    cats = {}
    for r in results:
        cat = r.get("category", "기타")
        cats[cat] = cats.get(cat, 0) + 1

    # 브랜드 집계
    brands = {}
    for r in results:
        for b in r.get("brands_mentioned", []):
            brands[b["name"]] = brands.get(b["name"], 0) + b.get("count", 1)
    top_brands = sorted(brands.items(), key=lambda x: x[1], reverse=True)[:15]

    # 타산업 기술
    cross_tech = []
    for r in results:
        for t in r.get("cross_industry_tech", []):
            cross_tech.append({"title": r["title"], "tech": t, "cat": r.get("category","")})

    # 카드 HTML 생성
    cards_html = ""
    for r in results:
        found_badge = '<span class="badge ok">✅ 검색됨</span>' if r.get("found") else '<span class="badge fail">❌ 못찾음</span>'
        score = r.get("importance_score", 0)
        score_color = "#28a745" if score >= 7 else "#ffc107" if score >= 4 else "#dc3545"
        brands_html = "".join([f'<span class="tag">{b["name"]}</span>' for b in r.get("brands_mentioned", [])[:4]])
        keywords_html = "".join([f'<span class="keyword">{k}</span>' for k in r.get("keywords", [])[:5]])
        cross_html = ""
        if r.get("cross_industry_tech"):
            cross_html = f'<div class="cross-tech">🔬 타산업: {", ".join(r["cross_industry_tech"])}</div>'
        reqs_html = "".join([f"<li>{req}</li>" for req in r.get("user_requirements", [])[:3]])
        cards_html += f"""
        <div class="card">
            <div class="card-header">
                <div class="card-title">{r['title'][:70]}</div>
                <div class="card-meta">
                    {found_badge}
                    <span class="cat-badge">{r.get('category','기타')}</span>
                    <span class="score" style="color:{score_color}">⭐ {score}/10</span>
                </div>
            </div>
            <div class="card-body">
                <div class="section-label">💡 인사이트</div>
                <p class="insight-text">{r.get('insight','')}</p>
                {f'<div class="section-label">👥 사용자 요구</div><ul class="req-list">{reqs_html}</ul>' if reqs_html else ''}
                <div class="tags-row">{brands_html}</div>
                <div class="keywords-row">{keywords_html}</div>
                {cross_html}
            </div>
        </div>"""

    # 카테고리 차트 데이터
    cat_labels = json.dumps(list(cats.keys()), ensure_ascii=False)
    cat_data = json.dumps(list(cats.values()))
    brand_labels = json.dumps([b[0] for b in top_brands], ensure_ascii=False)
    brand_data = json.dumps([b[1] for b in top_brands])

    html = f"""<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>DW 인사이트 대시보드</title>
<script src="https://cdnjs.cloudflare.com/ajax/libs/Chart.js/4.4.0/chart.umd.min.js"></script>
<style>
  * {{ margin:0; padding:0; box-sizing:border-box; }}
  body {{ font-family: 'Segoe UI', sans-serif; background:#0D1117; color:#C9D1D9; min-height:100vh; }}
  .topbar {{ background:#161B22; border-bottom:1px solid #30363D; padding:16px 32px; display:flex; align-items:center; justify-content:space-between; }}
  .logo {{ font-size:20px; font-weight:700; color:#58A6FF; letter-spacing:-0.5px; }}
  .timestamp {{ font-size:12px; color:#8B949E; }}
  .main {{ max-width:1400px; margin:0 auto; padding:24px 32px; }}
  .stats-row {{ display:grid; grid-template-columns:repeat(4,1fr); gap:16px; margin-bottom:24px; }}
  .stat-card {{ background:#161B22; border:1px solid #30363D; border-radius:12px; padding:20px; text-align:center; }}
  .stat-num {{ font-size:36px; font-weight:700; color:#58A6FF; }}
  .stat-label {{ font-size:13px; color:#8B949E; margin-top:4px; }}
  .charts-row {{ display:grid; grid-template-columns:1fr 1fr; gap:16px; margin-bottom:24px; }}
  .chart-box {{ background:#161B22; border:1px solid #30363D; border-radius:12px; padding:20px; }}
  .chart-title {{ font-size:14px; font-weight:600; color:#F0F6FF; margin-bottom:16px; }}
  .cards-section {{ margin-bottom:24px; }}
  .section-title {{ font-size:16px; font-weight:700; color:#F0F6FF; margin-bottom:16px; padding-bottom:8px; border-bottom:1px solid #30363D; }}
  .cards-grid {{ display:grid; grid-template-columns:repeat(auto-fill, minmax(380px,1fr)); gap:16px; }}
  .card {{ background:#161B22; border:1px solid #30363D; border-radius:12px; overflow:hidden; transition:border-color .2s; }}
  .card:hover {{ border-color:#58A6FF; }}
  .card-header {{ padding:16px; background:#0D1117; border-bottom:1px solid #21262D; }}
  .card-title {{ font-size:14px; font-weight:600; color:#F0F6FF; margin-bottom:8px; line-height:1.4; }}
  .card-meta {{ display:flex; gap:8px; align-items:center; flex-wrap:wrap; }}
  .badge {{ font-size:11px; padding:2px 8px; border-radius:20px; }}
  .badge.ok {{ background:#1A3A2A; color:#3FB950; }}
  .badge.fail {{ background:#3A1A1A; color:#F85149; }}
  .cat-badge {{ font-size:11px; padding:2px 8px; border-radius:20px; background:#1C2A3A; color:#58A6FF; }}
  .score {{ font-size:12px; font-weight:600; }}
  .card-body {{ padding:16px; }}
  .section-label {{ font-size:11px; color:#8B949E; text-transform:uppercase; letter-spacing:0.5px; margin-bottom:6px; }}
  .insight-text {{ font-size:13px; color:#C9D1D9; line-height:1.6; margin-bottom:12px; }}
  .req-list {{ margin:0 0 12px 16px; }}
  .req-list li {{ font-size:12px; color:#8B949E; margin-bottom:3px; }}
  .tags-row {{ display:flex; flex-wrap:wrap; gap:4px; margin-bottom:6px; }}
  .tag {{ font-size:11px; padding:2px 8px; background:#21262D; border:1px solid #30363D; border-radius:20px; color:#C9D1D9; }}
  .keyword {{ font-size:11px; padding:2px 6px; background:#1C2A3A; border-radius:4px; color:#58A6FF; }}
  .keywords-row {{ display:flex; flex-wrap:wrap; gap:4px; margin-bottom:6px; }}
  .cross-tech {{ font-size:11px; color:#F0883E; margin-top:8px; padding:6px 10px; background:#2A1A0A; border-radius:6px; border-left:3px solid #F0883E; }}
  .cross-section {{ background:#161B22; border:1px solid #30363D; border-radius:12px; padding:20px; margin-bottom:24px; }}
  .cross-item {{ padding:10px 0; border-bottom:1px solid #21262D; display:flex; gap:12px; align-items:flex-start; }}
  .cross-item:last-child {{ border-bottom:none; }}
  .cross-item-tech {{ font-size:13px; color:#F0883E; min-width:200px; }}
  .cross-item-title {{ font-size:12px; color:#8B949E; }}
  .filter-row {{ display:flex; gap:8px; margin-bottom:16px; flex-wrap:wrap; }}
  .filter-btn {{ padding:6px 14px; border:1px solid #30363D; border-radius:20px; background:transparent; color:#8B949E; cursor:pointer; font-size:12px; transition:all .2s; }}
  .filter-btn.active, .filter-btn:hover {{ border-color:#58A6FF; color:#58A6FF; background:#1C2A3A; }}
</style>
</head>
<body>
<div class="topbar">
  <div class="logo">🔍 DW 인사이트 대시보드</div>
  <div class="timestamp">분석일시: {datetime.now().strftime('%Y년 %m월 %d일 %H:%M')}</div>
</div>
<div class="main">

  <!-- 통계 -->
  <div class="stats-row">
    <div class="stat-card"><div class="stat-num">{total}</div><div class="stat-label">총 스레드</div></div>
    <div class="stat-card"><div class="stat-num" style="color:#3FB950">{found}</div><div class="stat-label">검색 성공</div></div>
    <div class="stat-card"><div class="stat-num" style="color:#F85149">{not_found}</div><div class="stat-label">검색 실패</div></div>
    <div class="stat-card"><div class="stat-num" style="color:#F0883E">{avg_score}</div><div class="stat-label">평균 중요도</div></div>
  </div>

  <!-- 차트 -->
  <div class="charts-row">
    <div class="chart-box">
      <div class="chart-title">📊 카테고리 분포</div>
      <canvas id="catChart" height="220"></canvas>
    </div>
    <div class="chart-box">
      <div class="chart-title">🏷️ 브랜드 언급 빈도 Top 15</div>
      <canvas id="brandChart" height="220"></canvas>
    </div>
  </div>

  <!-- 타산업 기술 -->
  {f'''<div class="cross-section">
    <div class="section-title">🔬 타 산업 기술 언급 ({len(cross_tech)}건)</div>
    {"".join([f'<div class="cross-item"><div class="cross-item-tech">• {c["tech"]}</div><div class="cross-item-title">{c["title"][:60]}</div></div>' for c in cross_tech])}
  </div>''' if cross_tech else ''}

  <!-- 카드 -->
  <div class="cards-section">
    <div class="section-title">📋 스레드별 인사이트</div>
    <div class="filter-row" id="filterRow"></div>
    <div class="cards-grid" id="cardsGrid">
      {cards_html}
    </div>
  </div>

</div>

<script>
// 카테고리 차트
new Chart(document.getElementById('catChart'), {{
  type: 'doughnut',
  data: {{
    labels: {cat_labels},
    datasets: [{{ data: {cat_data}, backgroundColor: ['#58A6FF','#3FB950','#F0883E','#F85149','#BC8CFF','#79C0FF','#56D364'] }}]
  }},
  options: {{ plugins: {{ legend: {{ labels: {{ color:'#C9D1D9', font:{{size:12}} }} }} }}, responsive:true }}
}});

// 브랜드 차트
new Chart(document.getElementById('brandChart'), {{
  type: 'bar',
  data: {{
    labels: {brand_labels},
    datasets: [{{ data: {brand_data}, backgroundColor: '#1F6FEB', borderRadius: 4 }}]
  }},
  options: {{
    indexAxis: 'y',
    plugins: {{ legend: {{ display:false }} }},
    scales: {{
      x: {{ ticks: {{ color:'#8B949E' }}, grid: {{ color:'#21262D' }} }},
      y: {{ ticks: {{ color:'#C9D1D9', font:{{size:11}} }}, grid: {{ display:false }} }}
    }},
    responsive: true
  }}
}});

// 필터 버튼
const cats = {cat_labels};
const filterRow = document.getElementById('filterRow');
const btn0 = document.createElement('button');
btn0.className = 'filter-btn active';
btn0.textContent = '전체';
btn0.onclick = () => {{ document.querySelectorAll('.card').forEach(c=>c.style.display=''); document.querySelectorAll('.filter-btn').forEach(b=>b.classList.remove('active')); btn0.classList.add('active'); }};
filterRow.appendChild(btn0);
cats.forEach(cat => {{
  const btn = document.createElement('button');
  btn.className = 'filter-btn';
  btn.textContent = cat;
  btn.onclick = () => {{
    document.querySelectorAll('.filter-btn').forEach(b=>b.classList.remove('active'));
    btn.classList.add('active');
    document.querySelectorAll('.card').forEach(c => {{
      const badge = c.querySelector('.cat-badge');
      c.style.display = badge && badge.textContent === cat ? '' : 'none';
    }});
  }};
  filterRow.appendChild(btn);
}});
</script>
</body>
</html>"""

    Path(output_path).write_text(html, encoding="utf-8")
    print(f"✅ 대시보드 저장: {output_path}")


def main():
    print("=" * 55)
    print(" DW 인사이트 분석기")
    print("=" * 55)

    titles = load_titles(TITLES_FILE)
    if not titles:
        return

    print(f"\n총 {len(titles)}개 제목 분석 시작\n")

    client = anthropic.Anthropic(api_key=API_KEY)
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    results = []
    for i, title in enumerate(titles, 1):
        result = analyze_title(client, title, i, len(titles))
        results.append(result)
        if i < len(titles):
            time.sleep(DELAY)

    timestamp = datetime.now().strftime("%Y%m%d_%H%M")
    excel_path = f"{OUTPUT_DIR}/dw_insight_{timestamp}.xlsx"
    dash_path  = f"{OUTPUT_DIR}/dw_dashboard_{timestamp}.html"

    print("\n📊 결과 저장 중...")
    build_excel(results, excel_path)
    build_dashboard(results, dash_path)

    print(f"\n🎉 완료!")
    print(f"   대시보드: {dash_path}")
    print(f"   엑셀:     {excel_path}")
    print(f"\n브라우저에서 {dash_path} 파일을 열어보세요!")


if __name__ == "__main__":
    main()
