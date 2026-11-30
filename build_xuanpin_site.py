#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Build the 新气象选品总表 static GitHub Pages site.

Reads qualified SKUs (做 / 待打样 only) from the shared-sheet CSV snapshot
and daily profit workbooks, then writes index.html plus files/*.xlsx and
files/*.xlsx.b64 for download.

Usage:
  python3 build_xuanpin_site.py
  python3 build_xuanpin_site.py --out /path/to/site --csv /path/to/选品总表.csv

After adding a new daily xlsx and appending rows to the CSV snapshot
(or re-exporting 选品总表), rerun this script and commit the site output.
"""
from __future__ import annotations

import argparse
import base64
import csv
import html
import re
import shutil
from collections import Counter, defaultdict, OrderedDict
from datetime import datetime
from pathlib import Path
from typing import Any
from zoneinfo import ZoneInfo

import openpyxl

HERE = Path(__file__).resolve().parent
DEFAULT_CSV = HERE / "xuanpin-site-data" / "选品总表.csv"
DEFAULT_OUT = HERE / "xuanpin-site"
PAGES_URL = "https://zfengyuan2023-debug.github.io/xuanpinbiao/"
REPO_URL = "https://github.com/zfengyuan2023-debug/xuanpinbiao"

# 2026-11-15 must use the 补发 file; 新气象选品-20261115.xlsx is a copy of the 14th.
XLSX_EXCEPTIONS = {
    "2026-11-15": HERE / "新气象选品-20261115-补发.xlsx",
}

def xlsx_for_date(iso: str) -> Path:
    if iso in XLSX_EXCEPTIONS:
        return XLSX_EXCEPTIONS[iso]
    ymd = iso.replace("-", "")
    return HERE / f"新气象选品-{ymd}.xlsx"

ASIN_RE = re.compile(r"/dp/([A-Z0-9]{10})")
FBA_REF_RE = re.compile(
    r"^ROUND\('?FBA费率表'?!([A-Z]+)(\d+)\s*\*\s*\(1\+燃油附加费率\)\s*,\s*2\)$",
    re.I,
)
SIMPLE_FBA_REF_RE = re.compile(r"^'?FBA费率表'?!([A-Z]+)(\d+)$", re.I)


def parse_asin(value: Any) -> str | None:
    if value is None:
        return None
    text = str(value).strip()
    m = ASIN_RE.search(text)
    if m:
        return m.group(1)
    if re.fullmatch(r"[A-Z0-9]{10}", text):
        return text
    return None


def named_params(wb) -> dict[str, float]:
    ws = wb["利润测算"]
    out = {}
    for name, defn in wb.defined_names.items():
        ref = defn.attr_text  # e.g. 利润测算!$F$4
        m = re.search(r"\$([A-Z]+)\$(\d+)", ref)
        if not m:
            continue
        col, row = m.group(1), int(m.group(2))
        val = ws[f"{col}{row}"].value
        if isinstance(val, (int, float)):
            out[name] = float(val)
    return out


def fba_cell_value(wb, col: str, row: int) -> float | None:
    ws = wb["FBA费率表"]
    val = ws[f"{col}{row}"].value
    if isinstance(val, (int, float)):
        return float(val)
    return None


def eval_fba(wb, formula: Any, params: dict[str, float]) -> float | None:
    if formula is None:
        return None
    if isinstance(formula, (int, float)):
        return float(formula)
    text = str(formula).strip()
    if text.startswith("="):
        text = text[1:].strip()
    fuel = params.get("燃油附加费率", 0.0)
    m = FBA_REF_RE.match(text.replace(" ", ""))
    if m:
        base = fba_cell_value(wb, m.group(1), int(m.group(2)))
        if base is None:
            return None
        return round(base * (1 + fuel), 2)
    m = SIMPLE_FBA_REF_RE.match(text.replace(" ", ""))
    if m:
        return fba_cell_value(wb, m.group(1), int(m.group(2)))
    # Rare: ROUND(number*(1+燃油附加费率),2) or a plain number string
    m = re.match(r"^ROUND\(([0-9.]+)\s*\*\s*\(1\+燃油附加费率\)\s*,\s*2\)$", text.replace(" ", ""), re.I)
    if m:
        return round(float(m.group(1)) * (1 + fuel), 2)
    try:
        return float(text)
    except ValueError:
        return None


def card_profit_eur(price, purchase_cny, length, width, height, weight, fba, params) -> float | None:
    """卡航利润 EUR from the official workbook identity.

    AC = G - H - J - T - U - V - W - X - Y
    """
    if any(v is None for v in (price, purchase_cny, length, width, height, weight, fba)):
        return None
    fx = params["汇率"]
    consumption = params.get("消费税", 0.0)
    card_rate = params["卡航报价"]
    commission = params["佣金率"]
    return_rate = params["退货率"]
    dim_div = params["体积重除数"]
    ad_share = params["广告占比"]
    vol_wt = (length * width * height) / dim_div
    cost_eur = purchase_cny / fx
    inbound = max(weight, vol_wt) * card_rate / fx
    vat = price / (1 + 0.19) * 0.19
    profit = (
        price
        - consumption
        - cost_eur
        - inbound
        - price * commission
        - fba
        - vat
        - price * return_rate
        - price * ad_share
    )
    return profit


def extract_profits(xlsx_path: Path) -> dict[str, float]:
    """ASIN → 卡航利润 (EUR) computed from the daily workbook formulas."""
    wb = openpyxl.load_workbook(xlsx_path, data_only=False, read_only=False)
    try:
        if "利润测算" not in wb.sheetnames:
            return {}
        params = named_params(wb)
        required = ["汇率", "卡航报价", "佣金率", "退货率", "体积重除数", "广告占比"]
        if any(k not in params for k in required):
            return {}
        ws = wb["利润测算"]
        out: dict[str, float] = {}
        # Product rows start at row 8; stop when country/name/link are gone.
        for row in range(8, ws.max_row + 1):
            country = ws.cell(row, 1).value
            name = ws.cell(row, 2).value
            link = ws.cell(row, 4).value
            if not name and not link:
                continue
            if country and str(country).startswith("本表"):
                break
            asin = parse_asin(link) or parse_asin(name)
            if not asin:
                continue
            price = ws.cell(row, 7).value
            purchase = ws.cell(row, 9).value
            length = ws.cell(row, 11).value
            width = ws.cell(row, 12).value
            height = ws.cell(row, 13).value
            weight = ws.cell(row, 16).value
            fba = eval_fba(wb, ws.cell(row, 22).value, params)
            nums = []
            for v in (price, purchase, length, width, height, weight):
                if not isinstance(v, (int, float)):
                    nums = None
                    break
                nums.append(float(v))
            if nums is None or fba is None:
                continue
            profit = card_profit_eur(*nums, fba, params)
            if profit is not None:
                out[asin] = profit
        return out
    finally:
        wb.close()


def load_rows(csv_path: Path) -> list[dict[str, str]]:
    text = csv_path.read_text(encoding="utf-8")
    rows = list(csv.DictReader(text.splitlines()))
    kept = []
    for r in rows:
        verdict = (r.get("结论") or "").strip()
        if verdict not in ("做", "待打样"):
            continue
        asin = (r.get("ASIN") or "").strip()
        if not asin:
            continue
        kept.append(r)
    return kept


def parse_rate(text: str) -> float | None:
    t = (text or "").strip().replace("%", "").replace("％", "")
    if not t:
        return None
    try:
        return float(t) / 100.0
    except ValueError:
        return None


def parse_price(text: str) -> float | None:
    t = (text or "").strip().replace("€", "").replace(",", ".")
    if not t:
        return None
    try:
        return float(t)
    except ValueError:
        return None


def fmt_eur(val: float | None) -> str:
    if val is None:
        return "—"
    return f"€{val:.2f}"


def fmt_pct(rate_text: str) -> str:
    t = (rate_text or "").strip()
    if not t:
        return "—"
    if t.endswith("%") or t.endswith("％"):
        return t.replace("％", "%")
    rate = parse_rate(t)
    if rate is None:
        return html.escape(t)
    return f"{rate * 100:.1f}%"


def fmt_date_cn(iso: str) -> str:
    y, m, d = iso.split("-")
    return f"{int(y)}年{int(m)}月{int(d)}日"


def public_xlsx_name(iso: str) -> str:
    ymd = iso.replace("-", "")
    return f"新气象选品-{ymd}.xlsx"


def esc(s: Any) -> str:
    return html.escape("" if s is None else str(s), quote=True)


CSS = """
    :root {
      --bg: #f6f4ef;
      --card: #fff;
      --ink: #1c1914;
      --muted: #6b6459;
      --line: #e6e0d4;
      --enter: #0f7a4a;
      --enter-bg: #e6f6ee;
      --watch: #9a5b00;
      --watch-bg: #fff3dd;
      --drop: #8a1f1f;
      --accent: #1f4e79;
      --link: #0b57a8;
      --no: #8a1f1f;
      --no-bg: #fdecec;
      --dot: #c45c00;
    }
    * { box-sizing: border-box; }
    body {
      margin: 0;
      font-family: "PingFang SC", "Hiragino Sans GB", "Noto Sans SC",
        "Microsoft YaHei", sans-serif;
      background: var(--bg);
      color: var(--ink);
      line-height: 1.55;
    }
    header {
      background: #1b2a41;
      color: #fff;
      padding: 28px 20px 24px;
    }
    header .wrap, main, footer { max-width: 1180px; margin: 0 auto; }
    h1 { margin: 0 0 8px; font-size: 26px; font-weight: 700; letter-spacing: .02em; }
    header p { margin: 6px 0; color: #d7deea; font-size: 14px; }
    .notes {
      margin-top: 14px;
      background: #243652;
      border-radius: 8px;
      padding: 12px 14px;
      font-size: 13px;
      color: #e8eef7;
    }
    .notes strong { color: #ffd47a; }
    nav {
      display: grid;
      grid-template-columns: repeat(auto-fill, minmax(200px, 1fr));
      gap: 8px;
      padding: 18px 20px 0;
      max-width: 1180px;
      margin: 0 auto;
    }
    nav a {
      display: flex;
      flex-direction: column;
      background: var(--card);
      border: 1px solid var(--line);
      border-radius: 8px;
      padding: 10px 12px;
      text-decoration: none;
      color: var(--ink);
    }
    nav a:hover { border-color: var(--accent); }
    nav a span { color: var(--muted); font-size: 12px; margin-top: 2px; }
    .toolbar {
      max-width: 1180px;
      margin: 16px auto 0;
      padding: 0 20px;
    }
    .filters {
      background: var(--card);
      border: 1px solid var(--line);
      border-radius: 12px;
      padding: 12px 14px;
      display: flex;
      flex-direction: column;
      gap: 10px;
    }
    .filter-row {
      display: flex;
      flex-wrap: wrap;
      gap: 8px;
      align-items: center;
    }
    .filter-label {
      color: var(--muted);
      font-size: 12px;
      min-width: 4.5em;
    }
    .seg {
      display: flex;
      flex-wrap: wrap;
      gap: 6px;
    }
    .seg button {
      appearance: none;
      border: 1px solid var(--line);
      background: #fff;
      color: var(--ink);
      border-radius: 999px;
      padding: 6px 12px;
      font-size: 13px;
      font-family: inherit;
      cursor: pointer;
      min-height: 36px;
    }
    .seg button[aria-pressed="true"] {
      background: var(--accent);
      border-color: var(--accent);
      color: #fff;
    }
    .filter-meta { color: var(--muted); font-size: 13px; margin-left: auto; }
    .sync-row { display: flex; flex-wrap: wrap; gap: 8px; align-items: center; }
    .sync-row button, .sync-row label {
      appearance: none;
      border: 1px solid var(--line);
      background: #faf7f1;
      color: var(--ink);
      border-radius: 6px;
      padding: 6px 10px;
      font-size: 12px;
      font-family: inherit;
      cursor: pointer;
      min-height: 34px;
    }
    .sync-hint { color: var(--muted); font-size: 12px; }
    section {
      background: var(--card);
      margin: 20px 20px;
      border-radius: 12px;
      border: 1px solid var(--line);
      overflow: hidden;
      box-shadow: 0 1px 2px #0000000d;
    }
    section.hidden { display: none; }
    .sec-head {
      padding: 16px 18px 12px;
      border-bottom: 1px solid var(--line);
      display: flex;
      flex-wrap: wrap;
      gap: 8px 16px;
      align-items: baseline;
    }
    h2 { margin: 0; font-size: 20px; }
    .meta { margin: 0; color: var(--muted); font-size: 14px; flex: 1; }
    .dl {
      background: var(--accent);
      color: #fff !important;
      text-decoration: none;
      padding: 7px 12px;
      border-radius: 6px;
      font-size: 13px;
      white-space: nowrap;
    }
    .dl:hover { filter: brightness(1.08); }
    .table-wrap { overflow-x: auto; }
    table { border-collapse: collapse; width: 100%; font-size: 13px; }
    th, td { padding: 8px 10px; border-bottom: 1px solid var(--line); text-align: left; vertical-align: top; }
    th { background: #faf7f1; font-weight: 600; white-space: nowrap; }
    td.n { color: var(--muted); width: 2em; }
    td.num { white-space: nowrap; font-variant-numeric: tabular-nums; }
    td.asin a { color: var(--link); text-decoration: none; font-family: ui-monospace, Menlo, Consolas, monospace; }
    td.asin a:hover { text-decoration: underline; }
    td.name { min-width: 12em; }
    td.idea { color: #3f3a33; min-width: 14em; }
    tr.unseen td.name { font-weight: 600; }
    tr.hidden-row { display: none; }
    .tag {
      display: inline-block;
      padding: 1px 8px;
      border-radius: 999px;
      font-size: 12px;
      font-weight: 600;
    }
    .tag.enter, strong.enter { color: var(--enter); }
    .tag.enter { background: var(--enter-bg); }
    .tag.watch, strong.watch { color: var(--watch); }
    .tag.watch { background: var(--watch-bg); }
    .dot {
      display: inline-block;
      width: 8px;
      height: 8px;
      border-radius: 50%;
      background: var(--dot);
      margin-right: 6px;
      vertical-align: middle;
    }
    tr:not(.unseen) .dot { visibility: hidden; }
    .seen-lab { color: var(--muted); font-size: 12px; }
    .actions { display: flex; flex-direction: column; gap: 6px; min-width: 7.5em; }
    .actions button {
      appearance: none;
      border: 1px solid var(--line);
      background: #fff;
      color: var(--ink);
      border-radius: 6px;
      padding: 5px 8px;
      font-size: 12px;
      font-family: inherit;
      cursor: pointer;
      min-height: 32px;
      text-align: center;
    }
    .actions button[aria-pressed="true"].want {
      background: var(--enter-bg);
      border-color: #9dceb4;
      color: var(--enter);
      font-weight: 600;
    }
    .actions button[aria-pressed="true"].skip {
      background: var(--no-bg);
      border-color: #e3b6b6;
      color: var(--no);
      font-weight: 600;
    }
    .actions button.seen-btn { color: var(--muted); }
    footer { padding: 12px 20px 40px; color: var(--muted); font-size: 12px; }
    footer a { color: var(--link); }
    @media (max-width: 720px) {
      h1 { font-size: 22px; }
      section { margin: 16px 12px; }
      nav { padding: 16px 12px 0; }
      .toolbar { padding: 0 12px; }
      td.idea { min-width: 10em; }
    }
"""

JS = r"""
  (function () {
    const TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
    function b64ToBlob(b64) {
      const clean = b64.replace(/\s/g, '');
      const bin = atob(clean);
      const arr = new Uint8Array(bin.length);
      for (let i = 0; i < bin.length; i++) arr[i] = bin.charCodeAt(i);
      return new Blob([arr], {type: TYPE});
    }
    function saveBlob(blob, name) {
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = name;
      document.body.appendChild(a);
      a.click();
      a.remove();
      setTimeout(function () { URL.revokeObjectURL(url); }, 1000);
    }
    document.querySelectorAll('a.dl').forEach(function (link) {
      link.addEventListener('click', function (ev) {
        ev.preventDefault();
        const name = link.getAttribute('download');
        const direct = link.getAttribute('href');
        const b64url = link.getAttribute('data-b64');
        fetch(direct).then(function (res) {
          if (res.ok) {
            const ct = (res.headers.get('content-type') || '').toLowerCase();
            if (ct.includes('sheet') || ct.includes('octet-stream') || ct.includes('excel') || ct.includes('zip')) {
              return res.blob().then(function (blob) { saveBlob(blob, name); });
            }
          }
          if (!b64url) throw new Error('no download source');
          return fetch(b64url).then(function (r) {
            if (!r.ok) throw new Error('b64 missing');
            return r.text().then(function (t) { saveBlob(b64ToBlob(t), name); });
          });
        }).catch(function (err) {
          alert('下载失败：' + err.message);
        });
      });
    });
  })();

  (function () {
    const VIEW_KEY = 'xuanpinbiao:viewed';
    const TAG_KEY = 'xuanpinbiao:tags';
    const VALID_TAGS = { '可以做': 1, '不想做': 1 };

    function loadMap(key) {
      try {
        const raw = localStorage.getItem(key);
        if (!raw) return {};
        const obj = JSON.parse(raw);
        return obj && typeof obj === 'object' ? obj : {};
      } catch (e) {
        return {};
      }
    }
    function saveMap(key, obj) {
      localStorage.setItem(key, JSON.stringify(obj));
    }

    const viewed = loadMap(VIEW_KEY);
    const tags = loadMap(TAG_KEY);
    let viewFilter = 'all';
    let tagFilter = 'all';

    const rows = Array.from(document.querySelectorAll('tr[data-asin]'));

    function isViewed(asin) { return !!viewed[asin]; }
    function getTag(asin) { return tags[asin] || ''; }

    function applyRowState(tr) {
      const asin = tr.getAttribute('data-asin');
      const seen = isViewed(asin);
      const tag = getTag(asin);
      tr.classList.toggle('unseen', !seen);
      tr.setAttribute('data-seen', seen ? '1' : '0');
      tr.setAttribute('data-tag', tag);
      const seenLab = tr.querySelector('.seen-lab');
      if (seenLab) seenLab.textContent = seen ? '已查看' : '未查看';
      const seenBtn = tr.querySelector('.seen-btn');
      if (seenBtn) seenBtn.textContent = seen ? '标为未查看' : '标为已查看';
      tr.querySelectorAll('.tag-btn').forEach(function (btn) {
        const val = btn.getAttribute('data-tag');
        btn.setAttribute('aria-pressed', tag === val ? 'true' : 'false');
      });
    }

    function markViewed(asin, value) {
      if (value) viewed[asin] = 1;
      else delete viewed[asin];
      saveMap(VIEW_KEY, viewed);
    }
    function setTag(asin, value) {
      if (value && VALID_TAGS[value]) tags[asin] = value;
      else delete tags[asin];
      saveMap(TAG_KEY, tags);
    }

    function matchFilters(tr) {
      const seen = tr.getAttribute('data-seen') === '1';
      const tag = tr.getAttribute('data-tag') || '';
      if (viewFilter === 'unseen' && seen) return false;
      if (viewFilter === 'seen' && !seen) return false;
      if (tagFilter === '可以做' && tag !== '可以做') return false;
      if (tagFilter === '不想做' && tag !== '不想做') return false;
      if (tagFilter === 'untagged' && tag) return false;
      return true;
    }

    function applyFilters() {
      const counts = { all: 0, unseen: 0, seen: 0, want: 0, skip: 0, untagged: 0 };
      rows.forEach(function (tr) {
        const seen = isViewed(tr.getAttribute('data-asin'));
        const tag = getTag(tr.getAttribute('data-asin'));
        counts.all += 1;
        if (seen) counts.seen += 1;
        else counts.unseen += 1;
        if (tag === '可以做') counts.want += 1;
        else if (tag === '不想做') counts.skip += 1;
        else counts.untagged += 1;
        const show = matchFilters(tr);
        tr.classList.toggle('hidden-row', !show);
      });
      document.querySelectorAll('section[id^="d-"]').forEach(function (sec) {
        const visible = sec.querySelectorAll('tr[data-asin]:not(.hidden-row)').length;
        sec.classList.toggle('hidden', visible === 0);
        const live = sec.querySelector('.live-count');
        if (live) live.textContent = String(visible);
      });
      const meta = document.getElementById('filter-count');
      if (meta) {
        const shown = document.querySelectorAll('tr[data-asin]:not(.hidden-row)').length;
        meta.textContent = '当前显示 ' + shown + ' / ' + counts.all +
          '（未查看 ' + counts.unseen + '，已查看 ' + counts.seen +
          '，可以做 ' + counts.want + '，不想做 ' + counts.skip + '）';
      }
      const btnAll = document.querySelector('[data-view="all"]');
      const btnUnseen = document.querySelector('[data-view="unseen"]');
      const btnSeen = document.querySelector('[data-view="seen"]');
      if (btnAll) btnAll.textContent = '全部 ' + counts.all;
      if (btnUnseen) btnUnseen.textContent = '未查看 ' + counts.unseen;
      if (btnSeen) btnSeen.textContent = '已查看 ' + counts.seen;
    }

    function refreshRow(tr) {
      applyRowState(tr);
      applyFilters();
    }

    rows.forEach(function (tr) {
      applyRowState(tr);
      const asin = tr.getAttribute('data-asin');
      tr.querySelectorAll('a[href*="amazon.de/dp/"]').forEach(function (a) {
        a.addEventListener('click', function () {
          markViewed(asin, true);
          refreshRow(tr);
        });
      });
      const seenBtn = tr.querySelector('.seen-btn');
      if (seenBtn) {
        seenBtn.addEventListener('click', function (ev) {
          ev.preventDefault();
          ev.stopPropagation();
          markViewed(asin, !isViewed(asin));
          refreshRow(tr);
        });
      }
      tr.querySelectorAll('.tag-btn').forEach(function (btn) {
        btn.addEventListener('click', function (ev) {
          ev.preventDefault();
          ev.stopPropagation();
          const val = btn.getAttribute('data-tag');
          setTag(asin, getTag(asin) === val ? '' : val);
          if (!isViewed(asin)) markViewed(asin, true);
          refreshRow(tr);
        });
      });
    });

    document.querySelectorAll('[data-view]').forEach(function (btn) {
      btn.addEventListener('click', function () {
        viewFilter = btn.getAttribute('data-view');
        document.querySelectorAll('[data-view]').forEach(function (b) {
          b.setAttribute('aria-pressed', b === btn ? 'true' : 'false');
        });
        applyFilters();
      });
    });
    document.querySelectorAll('[data-tag-filter]').forEach(function (btn) {
      btn.addEventListener('click', function () {
        tagFilter = btn.getAttribute('data-tag-filter');
        document.querySelectorAll('[data-tag-filter]').forEach(function (b) {
          b.setAttribute('aria-pressed', b === btn ? 'true' : 'false');
        });
        applyFilters();
      });
    });

    function exportState() {
      const payload = {
        v: 1,
        viewed: viewed,
        tags: tags,
        exportedAt: new Date().toISOString()
      };
      const text = JSON.stringify(payload);
      const ta = document.createElement('textarea');
      ta.value = text;
      document.body.appendChild(ta);
      ta.select();
      let ok = false;
      try { ok = document.execCommand('copy'); } catch (e) {}
      ta.remove();
      if (ok) {
        alert('已复制同步数据到剪贴板。在另一台设备打开本页，点「导入同步数据」粘贴即可。查看记录和标签只存在于当前浏览器，换手机或清缓存会丢失，请先导出。');
        return;
      }
      const blob = new Blob([text], {type: 'application/json'});
      saveBlob(blob, 'xuanpinbiao-sync.json');
    }
    function importState(text) {
      const data = JSON.parse(text);
      if (!data || typeof data !== 'object') throw new Error('格式不对');
      const incView = data.viewed || {};
      const incTags = data.tags || {};
      Object.keys(incView).forEach(function (k) {
        if (incView[k]) viewed[k] = 1;
      });
      Object.keys(incTags).forEach(function (k) {
        if (VALID_TAGS[incTags[k]]) tags[k] = incTags[k];
      });
      saveMap(VIEW_KEY, viewed);
      saveMap(TAG_KEY, tags);
      rows.forEach(applyRowState);
      applyFilters();
      alert('已导入查看记录和标签（按 ASIN 合并，不会丢掉你原来的标记）。');
    }
    const expBtn = document.getElementById('export-state');
    const impBtn = document.getElementById('import-state');
    const impFile = document.getElementById('import-file');
    if (expBtn) expBtn.addEventListener('click', exportState);
    if (impBtn) impBtn.addEventListener('click', function () {
      const text = window.prompt('粘贴之前导出的同步数据（JSON）：');
      if (!text) return;
      try { importState(text); } catch (e) { alert('导入失败：' + e.message); }
    });
    if (impFile) impFile.addEventListener('change', function () {
      const file = impFile.files && impFile.files[0];
      if (!file) return;
      const reader = new FileReader();
      reader.onload = function () {
        try { importState(String(reader.result || '')); }
        catch (e) { alert('导入失败：' + e.message); }
        impFile.value = '';
      };
      reader.readAsText(file);
    });

    function saveBlob(blob, name) {
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = name;
      document.body.appendChild(a);
      a.click();
      a.remove();
      setTimeout(function () { URL.revokeObjectURL(url); }, 1000);
    }

    applyFilters();
  })();
"""


def build_html(groups: "OrderedDict[str, list[dict]]", counts: dict, updated: str, date_list: list[str]) -> str:
    total = counts["total"]
    do_n = counts["做"]
    wait_n = counts["待打样"]
    dates_h = "、".join(date_list)
    nav_parts = []
    for iso, items in groups.items():
        c = Counter(r["结论"] for r in items)
        nav_parts.append(
            f'<a href="#d-{iso}">{fmt_date_cn(iso)}'
            f'<span>{c["做"]} 做 · {c["待打样"]} 待打样</span></a>'
        )
    sections = []
    for iso, items in groups.items():
        c = Counter(r["结论"] for r in items)
        fname = public_xlsx_name(iso)
        rows_html = []
        for i, r in enumerate(items, 1):
            verdict = r["结论"]
            tag_cls = "enter" if verdict == "做" else "watch"
            profit = r.get("_profit")
            link = r.get("德国站链接") or f"https://www.amazon.de/dp/{r['ASIN']}"
            rows_html.append(
                "        <tr data-asin=\"{asin}\">"
                "<td class=\"n\"><span class=\"dot\" aria-hidden=\"true\"></span>{n}</td>"
                "<td class=\"asin\"><a href=\"{link}\" rel=\"noopener\" target=\"_blank\">{asin}</a></td>"
                "<td class=\"name\">{name}</td>"
                "<td class=\"num\">{price}</td>"
                "<td class=\"num\">{profit}</td>"
                "<td class=\"num\">{rate}</td>"
                "<td><span class=\"tag {tag_cls}\">{verdict}</span></td>"
                "<td class=\"num\">{score}</td>"
                "<td>{bought}</td>"
                "<td class=\"idea\">{note}</td>"
                "<td class=\"actions\">"
                "<div class=\"seen-lab\">未查看</div>"
                "<button type=\"button\" class=\"seen-btn\">标为已查看</button>"
                "<button type=\"button\" class=\"tag-btn want\" data-tag=\"可以做\" aria-pressed=\"false\">可以做</button>"
                "<button type=\"button\" class=\"tag-btn skip\" data-tag=\"不想做\" aria-pressed=\"false\">不想做</button>"
                "</td>"
                "</tr>".format(
                    asin=esc(r["ASIN"]),
                    n=i,
                    link=esc(link),
                    name=esc(r.get("品名") or ""),
                    price=esc(fmt_eur(parse_price(r.get("售价EUR") or ""))),
                    profit=esc(fmt_eur(profit)),
                    rate=esc(fmt_pct(r.get("卡航利润率") or "")),
                    tag_cls=tag_cls,
                    verdict=esc(verdict),
                    score=esc(r.get("加权分") or ""),
                    bought=esc(r.get("上月购买") or ""),
                    note=esc(r.get("备注") or "").replace("\n", "<br>"),
                )
            )
        sections.append(
            f'''  <section id="d-{iso}">
    <div class="sec-head">
      <h2>{fmt_date_cn(iso)}</h2>
      <p class="meta">共 {len(items)} 个合格品，
      <strong class="enter">{c["做"]}</strong> 个做，
      <strong class="watch">{c["待打样"]}</strong> 个待打样
      ｜当前筛选显示 <span class="live-count">{len(items)}</span> 个</p>
      <a class="dl" href="files/{esc(fname)}" download="{esc(fname)}" data-b64="files/{esc(fname)}.b64">下载 Excel：{esc(fname)}</a>
    </div>
    <div class="table-wrap">
      <table>
        <thead>
          <tr>
            <th>#</th><th>ASIN</th><th>品名</th><th>售价</th>
            <th>卡航利润</th><th>卡航利润率</th><th>结论</th>
            <th>加权分</th><th>上月购买</th><th>备注</th><th>查看 / 标签</th>
          </tr>
        </thead>
        <tbody>
{chr(10).join(rows_html)}
        </tbody>
      </table>
    </div>
  </section>'''
        )

    return f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>新气象选品总表</title>
  <style>
{CSS}
  </style>
</head>
<body>
  <header>
    <div class="wrap">
      <h1>新气象选品总表</h1>
      <p>按日期浏览与下载每日选品表，共 {len(groups)} 期、{total} 个产品（{do_n} 做 / {wait_n} 待打样）。</p>
      <p>页面更新于 {esc(updated)}（北京时间 Asia/Shanghai）。日期：{esc(dates_h)}。</p>
      <div class="notes">
        <p><strong>采购价为估算，未在 1688 核实</strong>，请以表中黄色单元格为准，改价后卡航利润和结论可能变化。</p>
        <p>本页与 Excel 一并公开在 GitHub Pages，拿到链接的人也可以查看和下载。</p>
        <p>「做 / 待打样」是选品结论。「可以做 / 不想做」是你自己的标记，点 Amazon 链接或行内按钮会记下已查看。查看记录和标签保存在这台设备的浏览器里，换手机请先导出再导入。</p>
      </div>
    </div>
  </header>
  <nav>
    {''.join(nav_parts)}
  </nav>
  <div class="toolbar">
    <div class="filters">
      <div class="filter-row">
        <span class="filter-label">查看</span>
        <div class="seg" role="tablist" aria-label="查看筛选">
          <button type="button" data-view="all" aria-pressed="true">全部</button>
          <button type="button" data-view="unseen" aria-pressed="false">未查看</button>
          <button type="button" data-view="seen" aria-pressed="false">已查看</button>
        </div>
      </div>
      <div class="filter-row">
        <span class="filter-label">我的标签</span>
        <div class="seg" role="tablist" aria-label="标签筛选">
          <button type="button" data-tag-filter="all" aria-pressed="true">全部标签</button>
          <button type="button" data-tag-filter="可以做" aria-pressed="false">可以做</button>
          <button type="button" data-tag-filter="不想做" aria-pressed="false">不想做</button>
          <button type="button" data-tag-filter="untagged" aria-pressed="false">未标记</button>
        </div>
        <span class="filter-meta" id="filter-count"></span>
      </div>
      <div class="sync-row">
        <button type="button" id="export-state">导出同步数据</button>
        <button type="button" id="import-state">导入同步数据</button>
        <label>从文件导入<input id="import-file" type="file" accept="application/json,.json" hidden></label>
        <span class="sync-hint">查看和标签按 ASIN 保存在本机。导出后可在另一台设备导入，每日更新不会覆盖已有标记。</span>
      </div>
    </div>
  </div>
  <main>
{chr(10).join(sections)}
  </main>
  <footer>
    <p>归档地址：<a href="{PAGES_URL}">{PAGES_URL}</a> ｜ 仓库 <a href="{REPO_URL}">{REPO_URL}</a></p>
    <p>下载为原始 xlsx。若仓库无法直接存放二进制文件，页面会从同名的 .b64 文本还原后再保存。</p>
    <p>查看状态与个人标签仅存在于当前浏览器（localStorage），不是账号同步。新一天的产品默认为未查看。</p>
  </footer>
  <script>
{JS}
  </script>
</body>
</html>
"""


def copy_xlsx(iso: str, dest_dir: Path) -> Path:
    src = xlsx_for_date(iso)
    if not src.exists():
        raise FileNotFoundError(f"missing daily xlsx for {iso}: {src}")
    dest = dest_dir / public_xlsx_name(iso)
    shutil.copy2(src, dest)
    b64 = dest_dir / (dest.name + ".b64")
    b64.write_text(base64.b64encode(dest.read_bytes()).decode("ascii"), encoding="ascii")
    return dest


README = """# 新气象选品总表

新气象德国站选品展示站：按日期查看已选出的合格品（做 / 待打样），并下载每日详细利润表。

公开页面：<https://zfengyuan2023-debug.github.io/xuanpinbiao/>

站点文件同时放在本仓库，以及已开启 GitHub Pages 的 `zfengyuan2023-debug.github.io` 仓库的 `xuanpinbiao/` 目录（与 kaifabiao 同一套发布方式）。本仓库的 Pages 工作流还需要在 Settings → Pages 里把 Source 设为 GitHub Actions 后才会单独生效；在此之前请用上面的公开页面。

## 数据说明

- 只收录共享选品总表里已经核实的合格品，不编造未跑完日期的产品。
- 采购价为估算，未在 1688 核实；改价后卡航利润和结论可能变化。
- 本页与 Excel 一并公开在 GitHub Pages，拿到链接的人也可以查看和下载。
- 「做 / 待打样」是选品结论，不会被个人标签覆盖。

## 查看记录与个人标签

页面提供「全部 / 未查看 / 已查看」筛选，以及「可以做 / 不想做」个人标签。

- 点 Amazon 链接会标记为已查看，也可以用行内按钮改回未查看。
- 给产品打「可以做」或「不想做」时，也会记为已查看；再点一次同一标签即可取消。
- 标签和查看状态按 ASIN 保存在浏览器 localStorage，每日追加新产品时不会丢掉已有标记。
- 新产品默认是未查看。
- 换设备或清缓存会丢失记录。请用页内「导出同步数据 / 导入同步数据」在设备之间拷贝。这不是云端账号同步。

## 本地更新

构建脚本在选品工作目录和本仓库各有一份：

- `/workspace/amazon-ops/daily-selection/build_xuanpin_site.py`
- 本仓库根目录的 `build_xuanpin_site.py`

在选品目录放入新的 `新气象选品-YYYYMMDD.xlsx`（2026-11-15 必须用 `新气象选品-20261115-补发.xlsx`），把当天合格品追加进 `xuanpin-site-data/选品总表.csv`（或从共享总表重新导出），然后运行：

```bash
python3 build_xuanpin_site.py
```

再把生成的 `xuanpin-site/index.html` 和 `xuanpin-site/files/` 推到：

1. 本仓库 `main` 分支根目录
2. `zfengyuan2023-debug.github.io` 的 `xuanpinbiao/` 目录（这是当前可打开的公开地址）

不要改或推送到 `kaifabiao`。
"""

def main() -> None:
    parser = argparse.ArgumentParser(description="Build 新气象选品总表 GitHub Pages site")
    parser.add_argument("--csv", type=Path, default=DEFAULT_CSV)
    parser.add_argument("--out", type=Path, default=DEFAULT_OUT)
    args = parser.parse_args()

    rows = load_rows(args.csv)
    if not rows:
        raise SystemExit(f"no qualified rows in {args.csv}")

    # Group by date, newest first; within a date keep sheet order (做 then 待打样).
    groups: "OrderedDict[str, list[dict]]" = OrderedDict()
    for r in rows:
        iso = (r.get("选品日期") or "").strip()
        if iso not in groups:
            groups[iso] = []
        groups[iso].append(r)

    # Only dates that have a daily workbook (skip empty reviewed days).
    missing_xlsx = [d for d in groups if d not in XLSX_BY_DATE]
    if missing_xlsx:
        raise SystemExit(f"CSV has dates without a daily xlsx: {missing_xlsx}")

    profit_cache: dict[str, dict[str, float]] = {}
    missing_profit = []
    rate_mismatch = []
    for iso, items in groups.items():
        profit_cache[iso] = extract_profits(xlsx_for_date(iso))
        for r in items:
            asin = r["ASIN"]
            profit = profit_cache[iso].get(asin)
            r["_profit"] = profit
            if profit is None:
                missing_profit.append((iso, asin))
                continue
            rate = parse_rate(r.get("卡航利润率") or "")
            price = parse_price(r.get("售价EUR") or "")
            if rate is not None and price:
                implied = profit / price
                if abs(implied - rate) > 0.015:  # > 1.5 pp after sheet rounding
                    rate_mismatch.append((iso, asin, profit, implied, rate))

    counts = {
        "total": len(rows),
        "做": sum(1 for r in rows if r["结论"] == "做"),
        "待打样": sum(1 for r in rows if r["结论"] == "待打样"),
    }
    updated = datetime.now(ZoneInfo("Asia/Shanghai")).strftime("%Y-%m-%d %H:%M")
    date_list = list(groups.keys())

    out = args.out
    files_dir = out / "files"
    if out.exists():
        # Recreate generated artifacts only; keep unexpected files out of the way.
        if files_dir.exists():
            shutil.rmtree(files_dir)
        index = out / "index.html"
        if index.exists():
            index.unlink()
    files_dir.mkdir(parents=True, exist_ok=True)

    for iso in groups:
        copy_xlsx(iso, files_dir)

    html_text = build_html(groups, counts, updated, date_list)
    (out / "index.html").write_text(html_text, encoding="utf-8")
    # Script + readme copied next to the site so the repo can include them.
    shutil.copy2(Path(__file__), out / "build_xuanpin_site.py")
    (out / "README.md").write_text(README, encoding="utf-8")
    (out / ".nojekyll").write_text("", encoding="utf-8")
    wf = out / ".github" / "workflows"
    wf.mkdir(parents=True, exist_ok=True)
    (wf / "pages.yml").write_text(PAGES_WORKFLOW, encoding="utf-8")
    # Also keep a CSV snapshot in the site data folder if building in place.
    (out / "data").mkdir(exist_ok=True)
    shutil.copy2(args.csv, out / "data" / "选品总表.csv")

    # Stats for the operator
    print(f"Wrote {out / 'index.html'}")
    print(f"Dates: {len(groups)}  products: {counts['total']}  做 {counts['做']}  待打样 {counts['待打样']}")
    for iso, items in groups.items():
        c = Counter(r["结论"] for r in items)
        print(f"  {iso}: {len(items)} (做 {c['做']}, 待打样 {c['待打样']})")
    print(f"Missing 卡航利润: {len(missing_profit)}")
    for item in missing_profit[:30]:
        print("   ", item)
    print(f"Rate mismatch (>1.5pp): {len(rate_mismatch)}")
    for item in rate_mismatch[:20]:
        print("   ", item)


if __name__ == "__main__":
    main()
