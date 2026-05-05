#!/usr/bin/env python3
"""
Обрабатывает XLSX-файлы bankstats_YYYY_MM.xlsx и строит HTML-дашборд.

Использование:
    python build_dashboard.py --input-dir ./data --output ./dashboard_banks.html
    python build_dashboard.py --input-dir /path/to/Claude --output /path/to/Claude/dashboard_banks.html
"""

import argparse
import glob
import json
import re
from pathlib import Path

import pandas as pd


# ── Константы ─────────────────────────────────────────────────────────────────

MONTH_MAP = {
    "2025_01": "Янв 2025", "2025_02": "Фев 2025", "2025_03": "Мар 2025",
    "2025_04": "Апр 2025", "2025_05": "Май 2025", "2025_06": "Июн 2025",
    "2025_07": "Июл 2025", "2025_08": "Авг 2025", "2025_09": "Сен 2025",
    "2025_10": "Окт 2025", "2025_11": "Ноя 2025", "2025_12": "Дек 2025",
    "2026_01": "Янв 2026", "2026_02": "Фев 2026", "2026_03": "Мар 2026",
    "2026_04": "Апр 2026", "2026_05": "Май 2026", "2026_06": "Июн 2026",
    "2026_07": "Июл 2026", "2026_08": "Авг 2026", "2026_09": "Сен 2026",
    "2026_10": "Окт 2026", "2026_11": "Ноя 2026", "2026_12": "Дек 2026",
}

SKIP_NAMES = {"Всего", "Банки с участием государственной доли", "Другие банки", "nan"}

COLORS_38 = [
    "#2196F3","#4CAF50","#FF9800","#9C27B0","#F44336",
    "#00BCD4","#FFEB3B","#795548","#607D8B","#E91E63",
    "#3F51B5","#009688","#FF5722","#673AB7","#FFC107",
    "#8BC34A","#03A9F4","#FF4081","#00E676","#FFAB40",
    "#40C4FF","#69F0AE","#FFD740","#FF6D00","#651FFF",
    "#1DE9B6","#F50057","#00B0FF","#76FF03","#FFCA28",
    "#EA80FC","#80D8FF","#CCFF90","#FFD180","#FF9E80",
    "#A5D6A7","#90CAF9","#CE93D8",
]


# ── Парсинг XLSX ───────────────────────────────────────────────────────────────

def parse_file(filepath: Path, period: str) -> dict:
    """Извлекает данные по всем банкам из одного файла."""
    df = pd.read_excel(filepath, sheet_name="3", header=None)
    result = {}
    for _, row in df.iterrows():
        try:
            int(float(str(row[0])))
        except (ValueError, TypeError):
            continue
        name = str(row[1]).strip() if pd.notna(row[1]) else None
        if not name or name in SKIP_NAMES:
            continue
        def safe(v):
            return float(v) if pd.notna(v) else None
        result[name] = {
            "assets":   round(safe(row[2]) / 1000, 2) if safe(row[2]) else None,
            "credits":  round(safe(row[4]) / 1000, 2) if safe(row[4]) else None,
            "capital":  round(safe(row[6]) / 1000, 2) if safe(row[6]) else None,
            "deposits": round(safe(row[8]) / 1000, 2) if safe(row[8]) else None,
            "a_share":  round(safe(row[3]) * 100, 4)  if safe(row[3]) else None,
            "c_share":  round(safe(row[5]) * 100, 4)  if safe(row[5]) else None,
            "k_share":  round(safe(row[7]) * 100, 4)  if safe(row[7]) else None,
            "d_share":  round(safe(row[9]) * 100, 4)  if safe(row[9]) else None,
        }
    return result


def load_all_data(input_dir: Path) -> tuple[list[str], dict]:
    files = sorted(glob.glob(str(input_dir / "bankstats_*.xlsx")))
    if not files:
        raise FileNotFoundError(f"Нет файлов bankstats_*.xlsx в {input_dir}")

    periods, banks = [], {}
    for fpath in files:
        key = re.search(r"(\d{4}_\d{2})", fpath)
        if not key:
            continue
        period = MONTH_MAP.get(key.group(1), key.group(1))
        periods.append(period)
        month_data = parse_file(Path(fpath), period)
        for bank, vals in month_data.items():
            if bank not in banks:
                banks[bank] = {}
            banks[bank][period] = vals

    return periods, banks


# ── Риск-анализ ────────────────────────────────────────────────────────────────

def detect_liquidated(banks: dict, periods: list[str]) -> set:
    """Банки, присутствующие в ранних периодах, но отсутствующие в последнем."""
    last = periods[-1]
    return {b for b, d in banks.items() if last not in d}


def calc_risk(bank_data: dict, periods: list[str]) -> dict:
    def last_val(metric):
        for p in reversed(periods):
            v = bank_data.get(p, {}).get(metric)
            if v is not None:
                return v
        return 0

    def first_val(metric):
        for p in periods:
            v = bank_data.get(p, {}).get(metric)
            if v is not None:
                return v
        return 0

    caps = [(p, bank_data[p]["capital"]) for p in periods
            if p in bank_data and bank_data[p]["capital"]]
    if len(caps) < 2:
        return {"level": "low", "desc": "Недостаточно данных",
                "cap_change": 0, "consec_decline": 0, "asset_change": 0}

    first_cap, last_cap = caps[0][1], caps[-1][1]
    cap_chg = (last_cap - first_cap) / first_cap * 100

    consec = 0
    for i in range(len(caps) - 1, 0, -1):
        if caps[i][1] < caps[i - 1][1]:
            consec += 1
        else:
            break

    fa, la = first_val("assets"), last_val("assets")
    a_chg = (la - fa) / fa * 100 if fa else 0

    reasons, score = [], 0
    if cap_chg < -10:   score += 3; reasons.append(f"Капитал −{abs(cap_chg):.1f}% за период")
    elif cap_chg < 0:   score += 1; reasons.append(f"Капитал −{abs(cap_chg):.1f}% за период")
    if consec >= 3:     score += 3; reasons.append(f"Капитал снижается {consec} мес. подряд")
    elif consec == 2:   score += 2; reasons.append(f"Капитал снижается {consec} мес. подряд")
    elif consec == 1:   score += 1; reasons.append("Капитал снижается последний месяц")
    if a_chg < -5:      score += 2; reasons.append(f"Активы −{abs(a_chg):.1f}% за период")
    elif a_chg < 0:     score += 1; reasons.append(f"Активы −{abs(a_chg):.1f}%")
    if la < 500 and score >= 2:
        score += 1; reasons.append("Небольшой банк")

    level = "high" if score >= 4 else "medium" if score >= 2 else "low"
    desc  = "; ".join(reasons) if reasons else "Показатели стабильны или растут"
    return {"level": level, "desc": desc,
            "cap_change": round(cap_chg, 1),
            "consec_decline": consec,
            "asset_change": round(a_chg, 1)}


def calc_all_risks(banks: dict, periods: list[str]) -> dict:
    liquidated = detect_liquidated(banks, periods)
    result = {}
    for b, bdata in banks.items():
        r = calc_risk(bdata, periods)
        r["liquidated"] = b in liquidated
        result[b] = r
    return result


# ── HTML-дашборд ───────────────────────────────────────────────────────────────

def build_html(periods: list[str], banks: dict, risk: dict) -> str:
    data_js   = json.dumps({"periods": periods, "banks": banks, "risk": risk},
                            ensure_ascii=False, separators=(",", ":"))
    colors_js = json.dumps(dict(zip(sorted(banks.keys()), COLORS_38)),
                            ensure_ascii=False)

    return f"""<!DOCTYPE html>
<html lang="ru">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width,initial-scale=1.0">
<title>Дашборд банковского сектора — ЦБ РУз</title>
<script src="https://cdnjs.cloudflare.com/ajax/libs/Chart.js/4.4.1/chart.umd.min.js"></script>
<style>
  :root{{--bg:#0f1117;--surface:#1a1d27;--surface2:#23263a;--border:#2d3050;
        --text:#e2e8f0;--muted:#8892a4;--green:#22c55e;--yellow:#f59e0b;
        --red:#ef4444;--blue:#3b82f6;--accent:#6366f1;--grey:#6b7280}}
  *{{box-sizing:border-box;margin:0;padding:0}}
  body{{font-family:'Segoe UI',Arial,sans-serif;background:var(--bg);color:var(--text);min-height:100vh}}
  .header{{background:linear-gradient(135deg,#1e3a5f 0%,#0f2744 100%);
           padding:18px 28px;display:flex;align-items:center;justify-content:space-between;
           border-bottom:1px solid var(--border)}}
  .header h1{{font-size:1.25rem;font-weight:700;color:#fff}}
  .header .sub{{font-size:.78rem;color:#93b4d4;margin-top:3px}}
  .badge{{background:var(--accent);color:#fff;font-size:.75rem;padding:4px 12px;border-radius:20px;font-weight:600}}
  .tabs{{display:flex;gap:4px;padding:12px 28px 0;background:var(--surface);border-bottom:1px solid var(--border)}}
  .tab{{padding:8px 18px;border-radius:6px 6px 0 0;cursor:pointer;font-size:.85rem;color:var(--muted);
        border:1px solid transparent;border-bottom:none;transition:all .2s}}
  .tab:hover{{color:var(--text);background:var(--surface2)}}
  .tab.active{{color:#fff;background:var(--surface2);border-color:var(--border);font-weight:600}}
  .content{{padding:22px 28px}}.panel{{display:none}}.panel.active{{display:block}}
  .kpi-grid{{display:grid;grid-template-columns:repeat(4,1fr);gap:14px;margin-bottom:22px}}
  .kpi{{background:var(--surface);border:1px solid var(--border);border-radius:10px;padding:15px 18px}}
  .kpi .label{{font-size:.72rem;color:var(--muted);text-transform:uppercase;letter-spacing:.5px}}
  .kpi .value{{font-size:1.5rem;font-weight:700;color:#fff;margin:5px 0 3px}}
  .kpi .change{{font-size:.78rem}}.kpi .change.up{{color:var(--green)}}.kpi .change.down{{color:var(--red)}}
  .risk-bar{{display:flex;gap:10px;margin-bottom:20px;flex-wrap:wrap}}
  .risk-pill{{padding:5px 14px;border-radius:20px;font-size:.8rem;font-weight:600;cursor:pointer}}
  .risk-pill.high{{background:rgba(239,68,68,.2);color:#fca5a5;border:1px solid #ef4444}}
  .risk-pill.medium{{background:rgba(245,158,11,.2);color:#fcd34d;border:1px solid #f59e0b}}
  .risk-pill.low{{background:rgba(34,197,94,.15);color:#86efac;border:1px solid #22c55e}}
  .risk-pill.liquidated{{background:rgba(107,114,128,.2);color:#d1d5db;border:1px solid #6b7280}}
  .table-wrap{{background:var(--surface);border:1px solid var(--border);border-radius:10px;overflow:hidden}}
  .table-toolbar{{display:flex;align-items:center;gap:10px;padding:12px 16px;
                  border-bottom:1px solid var(--border);flex-wrap:wrap}}
  .table-toolbar input,.table-toolbar select{{background:var(--surface2);border:1px solid var(--border);
    color:var(--text);padding:6px 10px;border-radius:6px;font-size:.82rem}}
  .table-toolbar input{{width:210px}}
  table{{width:100%;border-collapse:collapse;font-size:.82rem}}
  thead th{{background:var(--surface2);padding:9px 13px;text-align:right;color:var(--muted);
            font-weight:600;font-size:.72rem;text-transform:uppercase;letter-spacing:.4px;
            border-bottom:1px solid var(--border);white-space:nowrap}}
  thead th:first-child{{text-align:left}}
  tbody tr{{border-bottom:1px solid rgba(255,255,255,.04);transition:background .15s;cursor:pointer}}
  tbody tr:hover{{background:var(--surface2)}}
  tbody tr.liquidated{{opacity:0.55}}
  tbody td{{padding:8px 13px;text-align:right}}
  tbody td:first-child{{text-align:left;font-weight:500}}
  .risk-dot{{display:inline-block;width:8px;height:8px;border-radius:50%;margin-right:6px}}
  .risk-dot.high{{background:var(--red);box-shadow:0 0 6px var(--red)}}
  .risk-dot.medium{{background:var(--yellow);box-shadow:0 0 5px var(--yellow)}}
  .risk-dot.low{{background:var(--green)}}
  .risk-dot.liquidated{{background:var(--grey)}}
  .risk-tag{{display:inline-block;padding:2px 8px;border-radius:4px;font-size:.7rem;font-weight:600}}
  .risk-tag.high{{background:rgba(239,68,68,.2);color:#fca5a5}}
  .risk-tag.medium{{background:rgba(245,158,11,.2);color:#fcd34d}}
  .risk-tag.low{{background:rgba(34,197,94,.15);color:#86efac}}
  .risk-tag.liquidated{{background:rgba(107,114,128,.2);color:#d1d5db}}
  .trend-up{{color:var(--green)}}.trend-dn{{color:var(--red)}}.trend-fl{{color:var(--muted)}}
  .chart-controls{{display:flex;gap:10px;margin-bottom:16px;flex-wrap:wrap;align-items:center}}
  .chart-controls select,.chart-controls input{{background:var(--surface2);border:1px solid var(--border);
    color:var(--text);padding:6px 10px;border-radius:6px;font-size:.82rem}}
  .ctrl-btn{{background:var(--surface2);border:1px solid var(--border);color:var(--text);
             padding:5px 12px;border-radius:5px;cursor:pointer;font-size:.79rem}}
  .ctrl-btn.risk-h{{background:rgba(239,68,68,.15);border-color:#ef4444;color:#fca5a5}}
  .ctrl-btn.risk-m{{background:rgba(245,158,11,.15);border-color:#f59e0b;color:#fcd34d}}
  .ctrl-btn.accent{{background:rgba(99,102,241,.15);border-color:var(--accent);color:#a5b4fc}}
  .bank-checkboxes{{display:flex;flex-wrap:wrap;gap:5px;max-height:110px;overflow-y:auto;
    background:var(--surface2);border:1px solid var(--border);border-radius:8px;
    padding:8px;margin-bottom:14px}}
  .bank-cb{{display:flex;align-items:center;gap:4px;font-size:.76rem;cursor:pointer;
            padding:2px 7px;border-radius:4px;transition:background .15s;white-space:nowrap}}
  .bank-cb:hover{{background:var(--border)}}
  .bank-cb.liquidated{{opacity:0.55}}
  .bank-cb input{{cursor:pointer;accent-color:var(--accent)}}
  .chart-grid{{display:grid;grid-template-columns:1fr 1fr;gap:16px}}
  .chart-box{{background:var(--surface);border:1px solid var(--border);border-radius:10px;padding:16px}}
  .chart-box h3{{font-size:.88rem;color:var(--muted);margin-bottom:12px;font-weight:600}}
  .chart-box canvas{{max-height:270px}}
  .risk-section-title{{font-size:.95rem;font-weight:700;margin:20px 0 12px;display:flex;align-items:center;gap:8px}}
  .risk-cards{{display:grid;grid-template-columns:repeat(auto-fill,minmax(320px,1fr));gap:14px;margin-bottom:4px}}
  .risk-card{{background:var(--surface);border-radius:10px;padding:16px}}
  .risk-card.high{{border:1px solid rgba(239,68,68,.5)}}
  .risk-card.medium{{border:1px solid rgba(245,158,11,.4)}}
  .risk-card.liquidated{{border:1px solid rgba(107,114,128,.4);opacity:0.8}}
  .risk-card h4{{font-size:.93rem;font-weight:700;margin-bottom:6px}}
  .risk-card.high h4{{color:#fca5a5}}.risk-card.medium h4{{color:#fcd34d}}
  .risk-card.liquidated h4{{color:#d1d5db}}
  .risk-card p{{font-size:.78rem;color:var(--muted);line-height:1.5}}
  .risk-metrics{{display:flex;gap:14px;margin-top:10px}}
  .risk-metric{{text-align:center}}
  .risk-metric .val{{font-size:1.05rem;font-weight:700}}
  .risk-metric .lbl{{font-size:.68rem;color:var(--muted);margin-top:2px}}
  .sparkline-row{{display:flex;gap:5px;align-items:center;margin-top:8px;flex-wrap:wrap}}
  .sp-val{{font-size:.7rem;color:var(--muted);padding:2px 5px;background:var(--surface2);border-radius:3px}}
  .sp-val.neg{{color:#fca5a5;background:rgba(239,68,68,.1)}}
  .sp-arrow{{font-size:.6rem;color:var(--border)}}
  .footer{{text-align:center;color:var(--muted);font-size:.73rem;padding:18px;
           border-top:1px solid var(--border);margin-top:14px}}
  @media(max-width:900px){{.kpi-grid{{grid-template-columns:1fr 1fr}}.chart-grid{{grid-template-columns:1fr}}}}
</style>
</head>
<body>
<div class="header">
  <div>
    <h1>🏦 Банковский сектор Узбекистана — Дашборд</h1>
    <div class="sub">Источник: Центральный банк РУз (cbu.uz) · {periods[0]} — {periods[-1]}</div>
  </div>
  <span class="badge">{len(periods)} периодов · {len(banks)} банков</span>
</div>
<div class="tabs">
  <div class="tab active" onclick="showPanel('overview',this)">Обзор</div>
  <div class="tab" onclick="showPanel('charts',this)">Графики</div>
  <div class="tab" onclick="showPanel('risk',this)">⚠️ Риски</div>
</div>
<div class="content">
  <div class="panel active" id="panel-overview">
    <div class="kpi-grid" id="kpi-grid"></div>
    <div class="risk-bar" id="risk-bar"></div>
    <div class="table-wrap">
      <div class="table-toolbar">
        <input type="text" id="search-input" placeholder="🔍 Поиск по названию..." oninput="filterTable()">
        <select id="risk-filter" onchange="filterTable()">
          <option value="">Все банки</option>
          <option value="high">🔴 Высокий риск</option>
          <option value="medium">🟡 Средний риск</option>
          <option value="low">🟢 Низкий риск</option>
          <option value="liquidated">🪦 Ликвидированные</option>
        </select>
        <select id="sort-select" onchange="sortTable()">
          <option value="assets-desc">↓ Активы</option>
          <option value="assets-asc">↑ Активы</option>
          <option value="cap-change-asc">↑ Изм. капитала</option>
          <option value="risk-asc">По риску</option>
        </select>
      </div>
      <table>
        <thead><tr>
          <th style="text-align:left">Банк</th>
          <th>Активы, млрд</th><th>Изм. активов</th>
          <th>Кредиты, млрд</th><th>Капитал, млрд</th>
          <th>Изм. капитала</th><th>Депозиты, млрд</th>
          <th>Пос. снижений</th><th>Риск</th>
        </tr></thead>
        <tbody id="table-body"></tbody>
      </table>
    </div>
  </div>
  <div class="panel" id="panel-charts">
    <div class="chart-controls">
      <input type="text" id="bank-search-cb" placeholder="Фильтр банков..." oninput="filterCheckboxes()" style="width:180px">
      <button class="ctrl-btn" onclick="selectAll(true)">Все</button>
      <button class="ctrl-btn" onclick="selectAll(false)">Сбросить</button>
      <button class="ctrl-btn risk-h" onclick="selectRisk('high')">🔴 Высокий риск</button>
      <button class="ctrl-btn risk-m" onclick="selectRisk('medium')">🟡 Средний риск</button>
      <button class="ctrl-btn accent" onclick="selectTop(10)">Топ-10</button>
    </div>
    <div class="bank-checkboxes" id="bank-checkboxes"></div>
    <div class="chart-grid">
      <div class="chart-box"><h3>📊 Активы (млрд сум)</h3><canvas id="chart-assets"></canvas></div>
      <div class="chart-box"><h3>💳 Кредиты (млрд сум)</h3><canvas id="chart-credits"></canvas></div>
      <div class="chart-box"><h3>🏛️ Капитал (млрд сум)</h3><canvas id="chart-capital"></canvas></div>
      <div class="chart-box"><h3>💰 Депозиты (млрд сум)</h3><canvas id="chart-deposits"></canvas></div>
    </div>
  </div>
  <div class="panel" id="panel-risk">
    <div class="risk-section-title"><span style="color:#fca5a5">🔴</span> Высокий риск</div>
    <div class="risk-cards" id="risk-cards-high"></div>
    <div class="risk-section-title" style="margin-top:24px"><span style="color:#fcd34d">🟡</span> Средний риск</div>
    <div class="risk-cards" id="risk-cards-medium"></div>
    <div id="liquidated-section" style="display:none">
      <div class="risk-section-title" style="margin-top:24px"><span>🪦</span> Ликвидированные банки</div>
      <div class="risk-cards" id="risk-cards-liquidated"></div>
    </div>
    <div class="chart-box" style="margin-top:22px">
      <h3>📉 Динамика капитала — банки с негативным трендом</h3>
      <canvas id="chart-risk-capital" style="max-height:300px"></canvas>
    </div>
    <div class="chart-box" style="margin-top:16px">
      <h3>📉 Динамика активов — банки с негативным трендом</h3>
      <canvas id="chart-risk-assets" style="max-height:300px"></canvas>
    </div>
  </div>
</div>
<div class="footer">Данные: ЦБ РУз · cbu.uz · «Сведения об основных показателях коммерческих банков» · {periods[0]}–{periods[-1]}</div>
<script>
const RAW={data_js};
const PERIODS=RAW.periods,BANKS=RAW.banks,RISK=RAW.risk;
const COLORS={colors_js};
function lastVal(b,m){{for(let i=PERIODS.length-1;i>=0;i--){{const v=(BANKS[b][PERIODS[i]]||{{}})[m];if(v!=null)return v;}}return 0;}}
function firstVal(b,m){{for(let i=0;i<PERIODS.length;i++){{const v=(BANKS[b][PERIODS[i]]||{{}})[m];if(v!=null)return v;}}return 0;}}
function lastPeriod(b){{for(let i=PERIODS.length-1;i>=0;i--){{if(BANKS[b][PERIODS[i]])return PERIODS[i];}}return '';}}
function pct(a,b){{return b?((a-b)/b*100).toFixed(1):'—';}}
function fmt(v){{return v==null?'—':v.toLocaleString('ru',{{maximumFractionDigits:1}});}}
function showPanel(name,el){{
  document.querySelectorAll('.panel').forEach(p=>p.classList.remove('active'));
  document.querySelectorAll('.tab').forEach(t=>t.classList.remove('active'));
  document.getElementById('panel-'+name).classList.add('active');el.classList.add('active');
  if(name==='charts')renderCharts();if(name==='risk')renderRisk();
}}
function renderKPIs(){{
  const metrics=[{{key:'assets',label:'Суммарные активы',icon:'📊'}},{{key:'credits',label:'Кредитный портфель',icon:'💳'}},{{key:'capital',label:'Совокупный капитал',icon:'🏛️'}},{{key:'deposits',label:'Депозиты',icon:'💰'}}];
  const activeB=Object.keys(BANKS).filter(b=>!RISK[b].liquidated);
  document.getElementById('kpi-grid').innerHTML=metrics.map(m=>{{
    let tl=0,tf=0;activeB.forEach(b=>{{tl+=lastVal(b,m.key)||0;tf+=firstVal(b,m.key)||0;}});
    const ch=pct(tl,tf),up=parseFloat(ch)>=0;
    return`<div class="kpi"><div class="label">${{m.icon}} ${{m.label}}</div><div class="value">${{fmt(tl)}}</div><div class="change ${{up?'up':'down'}}">${{up?'▲':'▼'}} ${{Math.abs(ch)}}% с ${{PERIODS[0]}}</div></div>`;
  }}).join('');
}}
function renderRiskBar(){{
  const c={{high:0,medium:0,low:0,liquidated:0}};
  Object.values(RISK).forEach(r=>{{if(r.liquidated)c.liquidated++;else c[r.level]++;}});
  let html=`
    <span class="risk-pill high" onclick="document.getElementById('risk-filter').value='high';filterTable()">🔴 Высокий риск: ${{c.high}} банка</span>
    <span class="risk-pill medium" onclick="document.getElementById('risk-filter').value='medium';filterTable()">🟡 Средний риск: ${{c.medium}} банков</span>
    <span class="risk-pill low" onclick="document.getElementById('risk-filter').value='low';filterTable()">🟢 Низкий риск: ${{c.low}} банков</span>`;
  if(c.liquidated>0)html+=`<span class="risk-pill liquidated" onclick="document.getElementById('risk-filter').value='liquidated';filterTable()">🪦 Ликвидированы: ${{c.liquidated}}</span>`;
  document.getElementById('risk-bar').innerHTML=html;
}}
let tableData=[];
function buildTableData(){{
  tableData=Object.keys(BANKS).map(b=>{{
    const la=lastVal(b,'assets'),fa=firstVal(b,'assets'),lc=lastVal(b,'capital'),fc=firstVal(b,'capital');
    const liq=RISK[b].liquidated;
    return{{name:b,assets:la,asset_change:parseFloat(pct(la,fa)),credits:lastVal(b,'credits'),
      capital:lc,cap_change:parseFloat(pct(lc,fc)),deposits:lastVal(b,'deposits'),
      consec:RISK[b].consec_decline,risk:RISK[b].level,risk_desc:RISK[b].desc,
      liquidated:liq,last_period:lastPeriod(b)}};
  }});renderTable(tableData);
}}
function renderTable(data){{
  document.getElementById('table-body').innerHTML=data.map(r=>{{
    const ac=r.asset_change>=0?'trend-up':'trend-dn',aa=r.asset_change>=0?'▲':'▼';
    const cc=r.cap_change>=0?'trend-up':'trend-dn',ca=r.cap_change>=0?'▲':'▼';
    const dotCls=r.liquidated?'liquidated':r.risk;
    const tag=r.liquidated
      ?`<span class="risk-tag liquidated" title="Последние данные: ${{r.last_period}}">🪦 Ликвидирован</span>`
      :`<span class="risk-tag ${{r.risk}}">${{r.risk==='high'?'🔴 Высокий':r.risk==='medium'?'🟡 Средний':'🟢 Низкий'}}</span>`;
    const nameCell=r.liquidated
      ?`<span class="risk-dot ${{dotCls}}"></span>${{r.name}} <span style="font-size:.7rem;color:var(--muted)">(до ${{r.last_period}})</span>`
      :`<span class="risk-dot ${{dotCls}}"></span>${{r.name}}`;
    return`<tr class="${{r.liquidated?'liquidated':''}}" title="${{r.liquidated?'Ликвидирован (нет данных в последнем периоде). '+r.risk_desc:r.risk_desc}}" onclick="gotoChart('${{r.name}}')">
      <td>${{nameCell}}</td>
      <td>${{fmt(r.assets)}}</td><td class="${{ac}}">${{aa}} ${{Math.abs(r.asset_change)}}%</td>
      <td>${{fmt(r.credits)}}</td><td>${{fmt(r.capital)}}</td>
      <td class="${{cc}}">${{ca}} ${{Math.abs(r.cap_change)}}%</td><td>${{fmt(r.deposits)}}</td>
      <td class="${{r.consec>=1?'trend-dn':'trend-fl'}}">${{r.consec>0?r.consec+' мес.':'—'}}</td>
      <td>${{tag}}</td>
    </tr>`;
  }}).join('');
}}
function filterTable(){{
  const q=document.getElementById('search-input').value.toLowerCase();
  const rf=document.getElementById('risk-filter').value;
  renderTable(tableData.filter(r=>{{
    if(q&&!r.name.toLowerCase().includes(q))return false;
    if(!rf)return true;
    if(rf==='liquidated')return r.liquidated;
    return r.risk===rf;
  }}));
}}
function sortTable(){{
  const s=document.getElementById('sort-select').value,ro={{high:0,medium:1,low:2}};
  if(s==='assets-desc')tableData.sort((a,b)=>b.assets-a.assets);
  else if(s==='assets-asc')tableData.sort((a,b)=>a.assets-b.assets);
  else if(s==='cap-change-asc')tableData.sort((a,b)=>a.cap_change-b.cap_change);
  else if(s==='risk-asc')tableData.sort((a,b)=>{{
    if(a.liquidated&&!b.liquidated)return 1;
    if(!a.liquidated&&b.liquidated)return -1;
    return ro[a.risk]-ro[b.risk];
  }});
  filterTable();
}}
function gotoChart(bank){{
  document.querySelectorAll('.tab')[1].click();
  selectedBanks.clear();selectedBanks.add(bank);filterCheckboxes();updateCharts();
}}
let charts={{}},selectedBanks=new Set();
function buildCheckboxes(){{
  const sorted=Object.keys(BANKS).sort((a,b)=>{{
    if(RISK[a].liquidated&&!RISK[b].liquidated)return 1;
    if(!RISK[a].liquidated&&RISK[b].liquidated)return -1;
    return lastVal(b,'assets')-lastVal(a,'assets');
  }});
  sorted.filter(b=>!RISK[b].liquidated).slice(0,10).forEach(b=>selectedBanks.add(b));
  Object.keys(RISK).filter(b=>RISK[b].level!=='low'&&!RISK[b].liquidated).forEach(b=>selectedBanks.add(b));
  renderCheckboxes(sorted);
}}
function renderCheckboxes(sorted){{
  const q=document.getElementById('bank-search-cb').value.toLowerCase();
  const vis=sorted.filter(b=>!q||b.toLowerCase().includes(q));
  document.getElementById('bank-checkboxes').innerHTML=vis.map(b=>{{
    const liq=RISK[b].liquidated;
    const col=liq?'#6b7280':(COLORS[b]||'#888');
    const r=RISK[b];
    const badge=liq?'🪦':r.level==='high'?'🔴':r.level==='medium'?'🟡':'';
    return`<label class="bank-cb${{liq?' liquidated':''}}" title="${{liq?'Ликвидирован (нет данных в последнем периоде)':''}}">
      <input type="checkbox" value="${{b}}" ${{selectedBanks.has(b)?'checked':''}}
        onchange="toggleBank('${{b}}',this.checked)" style="accent-color:${{col}}">
      <span style="width:7px;height:7px;border-radius:50%;background:${{col}};display:inline-block"></span>
      ${{badge}}${{b}}</label>`;
  }}).join('');
}}
function filterCheckboxes(){{
  const sorted=Object.keys(BANKS).sort((a,b)=>{{
    if(RISK[a].liquidated&&!RISK[b].liquidated)return 1;
    if(!RISK[a].liquidated&&RISK[b].liquidated)return -1;
    return lastVal(b,'assets')-lastVal(a,'assets');
  }});
  renderCheckboxes(sorted);
}}
function toggleBank(b,v){{v?selectedBanks.add(b):selectedBanks.delete(b);updateCharts();}}
function selectAll(v){{Object.keys(BANKS).forEach(b=>v?selectedBanks.add(b):selectedBanks.delete(b));filterCheckboxes();updateCharts();}}
function selectRisk(l){{selectedBanks.clear();Object.keys(RISK).filter(b=>RISK[b].level===l&&!RISK[b].liquidated).forEach(b=>selectedBanks.add(b));filterCheckboxes();updateCharts();}}
function selectTop(n){{selectedBanks.clear();Object.keys(BANKS).filter(b=>!RISK[b].liquidated).sort((a,b)=>lastVal(b,'assets')-lastVal(a,'assets')).slice(0,n).forEach(b=>selectedBanks.add(b));filterCheckboxes();updateCharts();}}
function mkDatasets(metric){{
  return Array.from(selectedBanks).map(b=>{{
    const liq=RISK[b]?.liquidated;
    const col=liq?'#6b7280':(COLORS[b]||'#888');
    return{{label:b,data:PERIODS.map(p=>(BANKS[b][p]||{{}})[metric]??null),
      borderColor:col,backgroundColor:col+'18',
      borderWidth:liq?1.5:(RISK[b]?.level==='high'?3:RISK[b]?.level==='medium'?2.5:1.5),
      borderDash:liq?[5,3]:[],
      pointRadius:liq?2:(RISK[b]?.level!=='low'?4:2),
      tension:0.3,spanGaps:true}};
  }});
}}
const cOpts={{responsive:true,maintainAspectRatio:true,
  plugins:{{legend:{{display:false}},tooltip:{{mode:'index',intersect:false,
    callbacks:{{label:c=>` ${{c.dataset.label}}: ${{c.parsed.y!=null?c.parsed.y.toLocaleString('ru',{{maximumFractionDigits:1}}):'—'}} млрд`}}}}}},
  scales:{{x:{{ticks:{{color:'#8892a4',font:{{size:10}}}},grid:{{color:'#2d3050'}}}},y:{{ticks:{{color:'#8892a4',font:{{size:10}}}},grid:{{color:'#2d3050'}}}}}}}};
function renderCharts(){{
  if(!document.getElementById('bank-checkboxes').children.length)buildCheckboxes();
  ['assets','credits','capital','deposits'].forEach(m=>{{
    const id='chart-'+m;if(charts[id])charts[id].destroy();
    charts[id]=new Chart(document.getElementById(id).getContext('2d'),
      {{type:'line',data:{{labels:PERIODS,datasets:mkDatasets(m)}},options:cOpts}});
  }});
}}
function updateCharts(){{
  ['assets','credits','capital','deposits'].forEach(m=>{{
    const id='chart-'+m;if(charts[id]){{charts[id].data.datasets=mkDatasets(m);charts[id].update();}}
  }});
}}
function renderRisk(){{
  const highB=Object.keys(RISK).filter(b=>RISK[b].level==='high'&&!RISK[b].liquidated);
  const medB=Object.keys(RISK).filter(b=>RISK[b].level==='medium'&&!RISK[b].liquidated);
  const liqB=Object.keys(RISK).filter(b=>RISK[b].liquidated);
  document.getElementById('risk-cards-high').innerHTML=highB.map(b=>riskCard(b,'high')).join('');
  document.getElementById('risk-cards-medium').innerHTML=medB.map(b=>riskCard(b,'medium')).join('');
  if(liqB.length>0){{
    document.getElementById('liquidated-section').style.display='';
    document.getElementById('risk-cards-liquidated').innerHTML=liqB.map(b=>liquidatedCard(b)).join('');
  }}
  const riskB=[...highB,...medB];
  function mkRiskChart(id,metric){{
    if(charts[id])charts[id].destroy();
    charts[id]=new Chart(document.getElementById(id).getContext('2d'),{{type:'line',
      data:{{labels:PERIODS,datasets:riskB.map(b=>{{
        const col=RISK[b].level==='high'?'#ef4444':'#f59e0b';
        return{{label:b,data:PERIODS.map(p=>(BANKS[b][p]||{{}})[metric]??null),
          borderColor:col,backgroundColor:col+'20',borderWidth:RISK[b].level==='high'?3:2,
          pointRadius:4,tension:0.3,spanGaps:true}};}})}},
      options:{{...cOpts,plugins:{{...cOpts.plugins,legend:{{display:true,labels:{{color:'#e2e8f0',font:{{size:11}},boxWidth:12}}}}}}}}}});
  }}
  mkRiskChart('chart-risk-capital','capital');mkRiskChart('chart-risk-assets','assets');
}}
function riskCard(b,level){{
  const r=RISK[b],la=lastVal(b,'assets'),fa=firstVal(b,'assets'),lc=lastVal(b,'capital'),fc=firstVal(b,'capital');
  const ac=pct(la,fa),cc=pct(lc,fc);
  const caps=PERIODS.map(p=>(BANKS[b][p]||{{}}).capital).filter(v=>v!=null);
  const spark=caps.map((v,i)=>{{
    const neg=i>0&&v<caps[i-1]?'neg':'';
    return`<span class="sp-val ${{neg}}">${{v.toFixed(0)}}</span>${{i<caps.length-1?'<span class="sp-arrow">›</span>':''}}`;
  }}).join('');
  return`<div class="risk-card ${{level}}">
    <h4>${{level==='high'?'🔴':'🟡'}} ${{b}}</h4><p>${{r.desc}}</p>
    <div class="risk-metrics">
      <div class="risk-metric"><div class="val" style="color:${{parseFloat(ac)>=0?'#22c55e':'#ef4444'}}">${{ac}}%</div><div class="lbl">Изм. активов</div></div>
      <div class="risk-metric"><div class="val" style="color:${{parseFloat(cc)>=0?'#22c55e':'#ef4444'}}">${{cc}}%</div><div class="lbl">Изм. капитала</div></div>
      <div class="risk-metric"><div class="val">${{fmt(lc)}}</div><div class="lbl">Капитал сейчас</div></div>
    </div>
    <div style="margin-top:9px;font-size:.7rem;color:var(--muted)">Капитал по месяцам (млрд):</div>
    <div class="sparkline-row">${{spark}}</div>
  </div>`;
}}
function liquidatedCard(b){{
  const r=RISK[b],lp=lastPeriod(b);
  const la=lastVal(b,'assets'),fa=firstVal(b,'assets'),lc=lastVal(b,'capital'),fc=firstVal(b,'capital');
  const ac=pct(la,fa),cc=pct(lc,fc);
  const caps=PERIODS.map(p=>(BANKS[b][p]||{{}}).capital).filter(v=>v!=null);
  const spark=caps.map((v,i)=>{{
    const neg=i>0&&v<caps[i-1]?'neg':'';
    return`<span class="sp-val ${{neg}}">${{v.toFixed(0)}}</span>${{i<caps.length-1?'<span class="sp-arrow">›</span>':''}}`;
  }}).join('');
  return`<div class="risk-card liquidated">
    <h4>🪦 ${{b}}</h4>
    <p style="color:#9ca3af">Отсутствует в последнем периоде. Последние данные: <strong>${{lp}}</strong>.</p>
    ${{r.desc&&r.desc!=='Недостаточно данных'?`<p style="margin-top:4px">${{r.desc}}</p>`:''}}
    <div class="risk-metrics">
      <div class="risk-metric"><div class="val" style="color:${{parseFloat(ac)>=0?'#22c55e':'#ef4444'}}">${{ac}}%</div><div class="lbl">Изм. активов</div></div>
      <div class="risk-metric"><div class="val" style="color:${{parseFloat(cc)>=0?'#22c55e':'#ef4444'}}">${{cc}}%</div><div class="lbl">Изм. капитала</div></div>
      <div class="risk-metric"><div class="val">${{fmt(lc)}}</div><div class="lbl">Последний капитал</div></div>
    </div>
    <div style="margin-top:9px;font-size:.7rem;color:var(--muted)">Капитал по месяцам (млрд):</div>
    <div class="sparkline-row">${{spark}}</div>
  </div>`;
}}
renderKPIs();renderRiskBar();buildTableData();sortTable();
</script>
</body></html>"""


# ── Точка входа ────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(description="Построить дашборд банковского сектора ЦБУ")
    parser.add_argument("--input-dir", type=Path, required=True,
                        help="Папка с файлами bankstats_*.xlsx")
    parser.add_argument("--output", type=Path, default=Path("dashboard_banks.html"),
                        help="Путь к выходному HTML-файлу")
    args = parser.parse_args()

    print(f"📂 Читаю файлы из {args.input_dir}...")
    periods, banks = load_all_data(args.input_dir)
    print(f"   Найдено: {len(banks)} банков, {len(periods)} периодов ({periods[0]} — {periods[-1]})")

    print("🔍 Рассчитываю риски...")
    risk = calc_all_risks(banks, periods)
    high       = [b for b, r in risk.items() if r["level"] == "high"   and not r["liquidated"]]
    medium     = [b for b, r in risk.items() if r["level"] == "medium" and not r["liquidated"]]
    liquidated = [b for b, r in risk.items() if r["liquidated"]]
    print(f"   🔴 Высокий риск ({len(high)}): {', '.join(high) or '—'}")
    print(f"   🟡 Средний риск ({len(medium)}): {', '.join(medium) or '—'}")
    if liquidated:
        print(f"   🪦 Ликвидированы ({len(liquidated)}): {', '.join(liquidated)}")

    print("🎨 Генерирую дашборд...")
    html = build_html(periods, banks, risk)
    args.output.parent.mkdir(parents=True, exist_ok=True)
    args.output.write_text(html, encoding="utf-8")
    print(f"✅ Готово: {args.output}  ({len(html)//1024} КБ)")


if __name__ == "__main__":
    main()
