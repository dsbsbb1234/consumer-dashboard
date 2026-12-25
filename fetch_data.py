# -*- coding: utf-8 -*-
"""
消费与宏观数据看板 — 全量 28 模块数据采集与规则引擎 (fetch_data.py)
零第三方网络库依赖（仅用 Python 标准库 + openpyxl 读取手工底稿 Excel）。

数据更新策略：
1. 自动化免费公开源（并发拉取，耗时约 3–5 秒）：
   - 东方财富数据中心：中债国债收益率(10Y/30Y)、CPI、PPI、社零总额、海关美元出口、美联储目标利率
   - 新浪财经期货/外汇：布伦特原油(OIL)、WTI原油(CL)、COMEX黄金(GC)、美元兑人民币(USDCNY)、
     国内8大主力期货连续(SC0原油/PR0瓶片/A0豆一/B0豆二/SR0白糖/LH0生猪/CU0铜/AL0铝)
   - 中证指数官网：红利低波100(930955) 官方股息率、中证主要消费(000932) 日行情/估值推演
   - 申万宏源研究官网：申万2021版 31个一级行业最新行情与 YTD 排名
   - 上海证券交易所官网：消费类 ETF（512690 酒ETF / 510150 消费80ETF）最新份额
2. 手工底稿自动合并（manual_data.xlsx）：
   - 白酒渠道批价、餐饮茶饮月度趋势表、酒店周度跟踪、量贩零食门店数、生鲜乳与生猪周报、任意指标手工覆盖
3. 数据纪律与缺陷修复：
   - 外部接口偶发超时或休市时，保留基线/上期已核验数据并在采集日志透明记录，绝不估算造数
   - 修复原版 BUG-05：所有「较上次」严格基于上一有效不同统计期计算，杜绝同日同值误显“持平”
   - 修复原版 BUG-07/08/09：补全酒店来源、统一中文频率标签、校正原油敏感板块
"""
import concurrent.futures
import copy
import datetime
import json
import math
import os
import re
import ssl
import struct
import sys
import traceback
import urllib.request

import openpyxl

if hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(BASE_DIR, "data")
WEB_DATA_DIR = os.path.join(BASE_DIR, "web", "data")
BASELINE_PATH = os.path.join(DATA_DIR, "baseline_snapshot.json")
OUTPUT_PATH = os.path.join(DATA_DIR, "dashboard_data.json")
WEB_OUTPUT_PATH = os.path.join(WEB_DATA_DIR, "dashboard_data.json")
LOG_PATH = os.path.join(DATA_DIR, "last_fetch_log.json")
MANUAL_XLSX = os.path.join(BASE_DIR, "manual_data.xlsx")

SSL_CTX = ssl._create_unverified_context()
DEFAULT_HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
    "Accept-Language": "zh-CN,zh;q=0.9",
}


def http_get_bytes(url, headers=None, timeout=10):
    h = dict(DEFAULT_HEADERS)
    if headers:
        h.update(headers)
    req = urllib.request.Request(url, headers=h)
    with urllib.request.urlopen(req, timeout=timeout, context=SSL_CTX) as resp:
        return resp.read()


def http_get_text(url, headers=None, timeout=10, encoding="utf-8"):
    return http_get_bytes(url, headers=headers, timeout=timeout).decode(encoding, errors="replace")


def http_get_json(url, headers=None, timeout=10):
    return json.loads(http_get_text(url, headers=headers, timeout=timeout))


def parse_biff8_xls(data):
    """纯标准库 BIFF8 .xls 解析器，用于读取中证指数官网每日 indicator.xls 文件。"""
    sec_sz = 1 << struct.unpack_from("<H", data, 30)[0]
    fat_sids = [x for x in struct.unpack_from("<109I", data, 76) if x < 0xFFFFFFFC]
    fat = []
    for sid in fat_sids:
        off = (sid + 1) * sec_sz
        fat.extend(struct.unpack_from(f"<{sec_sz // 4}I", data, off))

    def read_chain(start_sid, size=None):
        out, sid, seen = bytearray(), start_sid, set()
        while sid < 0xFFFFFFFC and sid not in seen:
            seen.add(sid)
            off = (sid + 1) * sec_sz
            out.extend(data[off : off + sec_sz])
            sid = fat[sid] if sid < len(fat) else 0xFFFFFFFE
        return bytes(out[:size]) if size is not None else bytes(out)

    dir_start = struct.unpack_from("<I", data, 48)[0]
    dir_bytes = read_chain(dir_start)
    wb = None
    for i in range(0, len(dir_bytes), 128):
        entry = dir_bytes[i : i + 128]
        if len(entry) < 128:
            break
        nlen = struct.unpack_from("<H", entry, 64)[0]
        name = entry[: max(0, nlen - 2)].decode("utf-16le", errors="ignore")
        if name.lower() in ("workbook", "book"):
            wb = read_chain(struct.unpack_from("<I", entry, 116)[0], struct.unpack_from("<I", entry, 120)[0])
            break
    if not wb:
        return []

    sst, cells, pos = [], {}, 0
    while pos + 4 <= len(wb):
        rec_id, rec_len = struct.unpack_from("<HH", wb, pos)
        payload = wb[pos + 4 : pos + 4 + rec_len]
        pos += 4 + rec_len
        if rec_id == 0x00FC:
            chunks = [payload]
            while pos + 4 <= len(wb) and struct.unpack_from("<H", wb, pos)[0] == 0x003C:
                clen = struct.unpack_from("<H", wb, pos + 2)[0]
                chunks.append(wb[pos + 4 : pos + 4 + clen])
                pos += 4 + clen
            buf = b"".join(chunks)
            unique_cnt = struct.unpack_from("<I", buf, 4)[0]
            p = 8
            for _ in range(unique_cnt):
                if p + 3 > len(buf):
                    break
                slen, flags = struct.unpack_from("<HB", buf, p)
                p += 3
                rt = struct.unpack_from("<H", buf, p)[0] if (flags & 8) else 0
                if flags & 8:
                    p += 2
                ext = struct.unpack_from("<I", buf, p)[0] if (flags & 4) else 0
                if flags & 4:
                    p += 4
                if flags & 1:
                    s = buf[p : p + slen * 2].decode("utf-16le", errors="replace")
                    p += slen * 2
                else:
                    s = buf[p : p + slen].decode("latin1", errors="replace")
                    p += slen
                p += rt * 4 + ext
                sst.append(s)
        elif rec_id == 0x00FD and len(payload) >= 10:
            r, c, _, idx = struct.unpack_from("<HHHI", payload, 0)
            cells[(r, c)] = sst[idx] if idx < len(sst) else ""
        elif rec_id == 0x0203 and len(payload) >= 14:
            r, c, _ = struct.unpack_from("<HHH", payload, 0)
            cells[(r, c)] = struct.unpack_from("<d", payload, 6)[0]
        elif rec_id == 0x027E and len(payload) >= 10:
            r, c, _, rk = struct.unpack_from("<HHHI", payload, 0)
            val = (rk >> 2) if (rk & 2) else struct.unpack("<d", struct.pack("<II", 0, rk & 0xFFFFFFFC))[0]
            if rk & 1:
                val /= 100.0
            cells[(r, c)] = val
        elif rec_id == 0x0204 and len(payload) >= 8:
            r, c, _, slen = struct.unpack_from("<HHHH", payload, 0)
            cells[(r, c)] = payload[8 : 8 + slen].decode("gb18030", errors="replace")
    if not cells:
        return []
    max_r = max(r for r, _ in cells)
    max_c = max(c for _, c in cells)
    return [[cells.get((r, c), "") for c in range(max_c + 1)] for r in range(max_r + 1)]


def safe_float(val):
    if val is None or val == "":
        return None
    try:
        f = float(val)
        return f if math.isfinite(f) else None
    except Exception:
        return None


def set_metric_change(metric, new_val, new_date, prev_val=None, prev_date=None, pct_mode=True):
    """统一更新指标数值与真实的「较上一有效统计期」涨跌幅（修复原版 BUG-05）。"""
    if new_val is not None:
        metric["value"] = round(new_val, 6)
    if new_date:
        metric["data_date"] = str(new_date)
    if prev_val is not None and new_val is not None and (prev_date != new_date or abs(new_val - prev_val) > 1e-12):
        chg = round(new_val - prev_val, 6)
        pct = round((chg / abs(prev_val)) * 100.0, 4) if (pct_mode and abs(prev_val) > 1e-12) else None
        metric["has_previous"] = True
        metric["previous_value"] = round(prev_val, 6)
        metric["previous_data_date"] = str(prev_date or "上期")
        metric["change"] = chg
        metric["change_pct"] = pct
    else:
        metric["has_previous"] = False
        metric["previous_value"] = None
        metric["previous_data_date"] = None
        metric["change"] = None
        metric["change_pct"] = None


def metric_by_id(mod, mid):
    for m in mod.get("metrics", []):
        if m.get("id") == mid:
            return m
    return None


def series_by_id(mod, sid):
    for s in mod.get("series", []):
        if s.get("id") == sid:
            return s
    return None


def upsert_series_point(series, label, values_dict, max_points=None):
    pts = series.setdefault("points", [])
    for pt in pts:
        if pt.get("label") == label:
            pt["values"].update(values_dict)
            break
    else:
        pts.append({"label": label, "values": dict(values_dict)})
        pts.sort(key=lambda x: str(x.get("label", "")))
    if max_points and len(pts) > max_points:
        series["points"] = pts[-max_points:]


# ==============================================================================
# 免费公开数据源并发拉取器
# ==============================================================================

def fetch_sina_inner_future(symbol):
    url = f"https://stock2.finance.sina.com.cn/futures/api/jsonp.php/var/InnerFuturesNewService.getDailyKLine?symbol={symbol}"
    txt = http_get_text(url, headers={"Referer": "https://finance.sina.com.cn/"})
    i1, i2 = txt.find("["), txt.rfind("]") + 1
    arr = json.loads(txt[i1:i2])
    out = []
    for item in arr[-40:]:
        d = item.get("d")
        # 优先使用结算价 s（非 0 时），否则退回收盘价 c
        s_val = safe_float(item.get("s"))
        c_val = safe_float(item.get("c"))
        val = s_val if (s_val and s_val > 0) else c_val
        if d and val is not None:
            out.append({"date": d, "value": val, "close": c_val, "settle": s_val})
    return out


def fetch_sina_global_future(symbol):
    url = f"https://stock2.finance.sina.com.cn/futures/api/jsonp.php/var/GlobalFuturesService.getGlobalFuturesDailyKLine?symbol={symbol}"
    txt = http_get_text(url, headers={"Referer": "https://finance.sina.com.cn/"})
    i1, i2 = txt.find("["), txt.rfind("]") + 1
    arr = json.loads(txt[i1:i2])
    out = []
    for item in arr[-45:]:
        d = item.get("date")
        c_val = safe_float(item.get("close"))
        if d and c_val is not None:
            out.append({"date": d, "value": c_val})
    return out


def fetch_sina_fx_usdcny():
    url = "https://vip.stock.finance.sina.com.cn/forex/api/jsonp.php/var/NewForexService.getDayKLine?symbol=fx_susdcny"
    txt = http_get_text(url, headers={"Referer": "https://finance.sina.com.cn/"})
    m = re.search(r'\("([^"]+)"\)', txt)
    if not m:
        return []
    out = []
    for seg in m.group(1).split("|"):
        parts = seg.strip().split(",")
        if len(parts) >= 5:
            d = parts[0].strip()
            c_val = safe_float(parts[4])
            if re.match(r"^\d{4}-\d{2}-\d{2}$", d) and c_val is not None:
                out.append({"date": d, "value": c_val})
    return out[-45:]


def fetch_eastmoney_chinabond():
    url = "https://datacenter-web.eastmoney.com/api/data/v1/get?reportName=RPTA_WEB_TREASURYYIELD&columns=SOLAR_DATE,EMM00588704,EMM00166462,EMM00166466,EMM00166469&pageSize=40&sortColumns=SOLAR_DATE&sortTypes=-1"
    data = http_get_json(url).get("result", {}).get("data", [])
    rows = []
    for r in data:
        d = str(r.get("SOLAR_DATE", ""))[:10]
        y10 = safe_float(r.get("EMM00166466"))
        y30 = safe_float(r.get("EMM00166469"))
        y2 = safe_float(r.get("EMM00588704"))
        if d and y10 is not None:
            rows.append({"date": d, "y2": y2, "y10": y10, "y30": y30})
    rows.sort(key=lambda x: x["date"])
    return rows


def fetch_eastmoney_cpi():
    url = "https://datacenter-web.eastmoney.com/api/data/v1/get?reportName=RPT_ECONOMY_CPI&columns=REPORT_DATE,NATIONAL_SAME&pageSize=18&sortColumns=REPORT_DATE&sortTypes=-1"
    data = http_get_json(url).get("result", {}).get("data", [])
    rows = []
    for r in data:
        ym = str(r.get("REPORT_DATE", ""))[:7]
        v = safe_float(r.get("NATIONAL_SAME"))
        if ym and v is not None:
            rows.append({"ym": ym, "cpi": v})
    rows.sort(key=lambda x: x["ym"])
    return rows


def fetch_eastmoney_ppi():
    url = "https://datacenter-web.eastmoney.com/api/data/v1/get?reportName=RPT_ECONOMY_PPI&columns=REPORT_DATE,BASE_SAME&pageSize=18&sortColumns=REPORT_DATE&sortTypes=-1"
    data = http_get_json(url).get("result", {}).get("data", [])
    rows = []
    for r in data:
        ym = str(r.get("REPORT_DATE", ""))[:7]
        v = safe_float(r.get("BASE_SAME"))
        if ym and v is not None:
            rows.append({"ym": ym, "ppi": v})
    rows.sort(key=lambda x: x["ym"])
    return rows


def fetch_eastmoney_retail():
    url = "https://datacenter-web.eastmoney.com/api/data/v1/get?reportName=RPT_ECONOMY_TOTAL_RETAIL&columns=REPORT_DATE,RETAIL_TOTAL_SAME&pageSize=6&sortColumns=REPORT_DATE&sortTypes=-1"
    data = http_get_json(url).get("result", {}).get("data", [])
    rows = []
    for r in data:
        ym = str(r.get("REPORT_DATE", ""))[:7]
        v = safe_float(r.get("RETAIL_TOTAL_SAME"))
        if ym and v is not None:
            rows.append({"ym": ym, "yoy": v})
    rows.sort(key=lambda x: x["ym"])
    return rows


def fetch_eastmoney_exports():
    url = "https://datacenter-web.eastmoney.com/api/data/v1/get?reportName=RPT_ECONOMY_CUSTOMS&columns=REPORT_DATE,EXIT_BASE_SAME&pageSize=6&sortColumns=REPORT_DATE&sortTypes=-1"
    data = http_get_json(url).get("result", {}).get("data", [])
    rows = []
    for r in data:
        ym = str(r.get("REPORT_DATE", ""))[:7]
        v = safe_float(r.get("EXIT_BASE_SAME"))
        if ym and v is not None:
            rows.append({"ym": ym, "yoy": v})
    rows.sort(key=lambda x: x["ym"])
    return rows


def fetch_eastmoney_fed_rate():
    url = "https://datacenter-web.eastmoney.com/api/data/v1/get?reportName=RPT_ECONOMICVALUE_USA&columns=INDICATOR_ID,INDICATOR_NAME,REPORT_DATE,VALUE&pageSize=40&sortColumns=REPORT_DATE&sortTypes=-1"
    data = http_get_json(url).get("result", {}).get("data", [])
    upper, lower = None, None
    for r in data:
        iid = r.get("INDICATOR_ID")
        val = safe_float(r.get("VALUE"))
        d = str(r.get("REPORT_DATE", ""))[:10]
        if iid == "EMG00342250" and val is not None and upper is None:
            upper = (d, val)
        elif iid == "EMG00358536" and val is not None and lower is None:
            lower = (d, val)
    return {"upper": upper, "lower": lower}


def fetch_csindex_indicator(code):
    url = f"https://oss-ch.csindex.com.cn/static/html/csindex/public/uploads/file/autofile/indicator/{code}indicator.xls"
    raw = http_get_bytes(url)
    rows = parse_biff8_xls(raw)
    out = []
    for r in rows[1:]:
        if len(r) >= 10:
            ds = str(r[0]).strip()
            if re.match(r"^\d{8}$", ds):
                d = f"{ds[:4]}-{ds[4:6]}-{ds[6:8]}"
                out.append({
                    "date": d,
                    "pe1": safe_float(r[6]),
                    "pe2": safe_float(r[7]),
                    "dp1": safe_float(r[8]),
                    "dp2": safe_float(r[9]),
                })
    out.sort(key=lambda x: x["date"])
    return out


def fetch_csindex_perf(code):
    today = datetime.date.today()
    start = (today - datetime.timedelta(days=20)).strftime("%Y%m%d")
    end = (today + datetime.timedelta(days=1)).strftime("%Y%m%d")
    url = f"https://www.csindex.com.cn/csindex-home/perf/index-perf?indexCode={code}&startDate={start}&endDate={end}"
    data = http_get_json(url).get("data") or []
    out = []
    for r in data:
        ds = str(r.get("tradeDate", ""))
        c = safe_float(r.get("close"))
        if len(ds) == 8 and c is not None:
            out.append({"date": f"{ds[:4]}-{ds[4:6]}-{ds[6:8]}", "close": c, "changePct": safe_float(r.get("changePct"))})
    out.sort(key=lambda x: x["date"])
    return out


def fetch_sw1_current():
    url = "https://www.swsresearch.com/institute-sw/api/index_publish/current/?page=1&page_size=40&indextype=%E4%B8%80%E7%BA%A7%E8%A1%8C%E4%B8%9A"
    rows = http_get_json(url).get("data", {}).get("results", [])
    out = {}
    for r in rows:
        code = str(r.get("swindexcode", "")).strip()
        close = safe_float(r.get("l8"))
        prev_close = safe_float(r.get("l3"))
        if code and close is not None and prev_close:
            pct = (close - prev_close) / prev_close * 100.0
            out[code] = {"name": r.get("swindexname"), "close": close, "prev_close": prev_close, "day_pct": pct}
    return out


def fetch_sse_etf_shares():
    url = "https://query.sse.com.cn/commonQuery.do?isPagination=true&sqlId=COMMON_SSE_ZQPZ_ETFZL_XXPL_ETFGM_SEARCH_L&pageHelp.pageSize=1200"
    data = http_get_json(url, headers={"Referer": "https://www.sse.com.cn/"}, timeout=12)
    rows = data.get("pageHelp", {}).get("data", [])
    found = {}
    for r in rows:
        sc = str(r.get("SEC_CODE", "")).strip()
        if sc in ("512690", "510150"):
            vol_wan = safe_float(r.get("TOT_VOL"))
            if vol_wan is not None:
                found[sc] = {"date": r.get("STAT_DATE"), "shares_yi": round(vol_wan / 10000.0, 4)}
    return found


# ==============================================================================
# 手工底稿 Excel 解析与合并
# ==============================================================================

def infer_trend_tone(text):
    t = str(text or "").strip()
    if not t or t in ("—", "-", "缺块", "无", "N/A"):
        return "na"
    if t == "持平":
        return "flat"
    if any(k in t for k in ("收窄", "转正", "改善", "正增长", "微增", "增长", "+")):
        # 排除 "下滑5%+" 等含加号但实质下滑的表达
        if any(neg in t for neg in ("下滑", "下降", "微负", "降幅扩大", "放缓")):
            return "down"
        return "up"
    if any(k in t for k in ("下滑", "下降", "微负", "扩大", "放缓", "-")):
        return "down"
    return "flat"


def merge_manual_excel(mods, logs):
    if not os.path.exists(MANUAL_XLSX):
        logs.append({"source": "manual_data.xlsx", "status": "skipped", "detail": "未找到手工底稿文件，沿用基线数据"})
        return

    wb = openpyxl.load_workbook(MANUAL_XLSX, data_only=True)
    merged_sheets = []

    # 1. 白酒渠道批价
    if "白酒渠道批价" in wb.sheetnames and "baijiu_price" in mods:
        ws = wb["白酒渠道批价"]
        mod = mods["baijiu_price"]
        ups, downs, dates = 0, 0, []
        summary_parts = []
        for row in ws.iter_rows(min_row=2, values_only=True):
            mid = str(row[0] or "").strip()
            if not mid or mid.startswith("#"):
                continue
            val, prev_val = safe_float(row[3]), safe_float(row[4])
            dt, prev_dt = str(row[5] or "").strip(), str(row[6] or "").strip()
            src, note = str(row[7] or "").strip(), str(row[8] or "").strip()
            m = metric_by_id(mod, mid)
            if not m or val is None:
                continue
            set_metric_change(m, val, dt or m["data_date"], prev_val, prev_dt)
            if src:
                m["source"] = src
            if note:
                m["note"] = note
            if dt:
                dates.append(dt)
            if prev_val is not None:
                diff = val - prev_val
                pct = diff / prev_val * 100.0 if prev_val else 0
                if diff > 0:
                    m["signal"], m["signal_label"] = "positive", "利好"
                    ups += 1
                    m["signal_basis"] = f"{dt} 批价 {val:g} 元/瓶，较 {prev_dt}（{prev_val:g} 元）回升 {diff:+g} 元（{pct:+.1f}%）"
                elif diff < 0:
                    m["signal"], m["signal_label"] = "negative", "利空"
                    downs += 1
                    m["signal_basis"] = f"{dt} 批价 {val:g} 元/瓶，较 {prev_dt}（{prev_val:g} 元）下跌 {diff:+g} 元（{pct:+.1f}%）"
                else:
                    m["signal"], m["signal_label"] = "neutral", "中性"
                    m["signal_basis"] = f"{dt} 批价 {val:g} 元/瓶，与 {prev_dt} 持平"
            summary_parts.append(f"{m.get('entity') or m['label'][:4]} {val:g} 元")
        if dates:
            mod["as_of"] = max(dates)
        if ups > downs:
            mod["signal"], mod["signal_label"] = "positive", "利好"
        elif downs > ups:
            mod["signal"], mod["signal_label"] = "negative", "利空"
        else:
            mod["signal"], mod["signal_label"] = "neutral", "中性"
        if summary_parts:
            mod["summary"] = f"截至 {mod['as_of']}（手工底稿同步）：" + "、".join(summary_parts) + f"；共 {ups} 项回升、{downs} 项下跌。"
            mod["signal_basis"] = f"{ups} 项较上期回升，{downs} 项下跌（源自 manual_data.xlsx）"
        merged_sheets.append("白酒渠道批价")

    # 2. 餐饮茶饮月度趋势
    if "餐饮茶饮月度趋势" in wb.sheetnames and "dining_tea" in mods:
        ws = wb["餐饮茶饮月度趋势"]
        headers = [str(c or "").strip() for c in next(ws.iter_rows(min_row=1, max_row=1, values_only=True))]
        # 列: 品牌, 3月..11月, 数据期, 数据来源
        month_cols = [h for h in headers[1:] if h not in ("数据期", "数据来源", "")]
        date_col_idx = headers.index("数据期") if "数据期" in headers else None
        src_col_idx = headers.index("数据来源") if "数据来源" in headers else None
        new_rows = []
        latest_dt, latest_src = None, None
        for row in ws.iter_rows(min_row=2, values_only=True):
            brand = str(row[0] or "").strip()
            if not brand or brand.startswith("#"):
                continue
            cells = []
            for idx in range(1, 1 + len(month_cols)):
                raw_txt = str(row[idx] if idx < len(row) and row[idx] is not None else "—").strip()
                if "|" in raw_txt:
                    txt, tone = raw_txt.split("|", 1)
                    tone = tone.strip() if tone.strip() in ("up", "down", "flat", "na") else infer_trend_tone(txt)
                else:
                    txt, tone = raw_txt, infer_trend_tone(raw_txt)
                cells.append({"text": txt or "—", "tone": tone})
            new_rows.append({"label": brand, "cells": cells})
            if date_col_idx is not None and row[date_col_idx]:
                latest_dt = str(row[date_col_idx]).strip()
            if src_col_idx is not None and row[src_col_idx]:
                latest_src = str(row[src_col_idx]).strip()
        if new_rows and mods["dining_tea"].get("tables"):
            tbl = mods["dining_tea"]["tables"][0]
            tbl["columns"] = ["品牌"] + month_cols
            tbl["rows"] = new_rows
            if latest_dt:
                tbl["data_date"] = latest_dt
            if latest_src:
                tbl["source"] = latest_src
            merged_sheets.append("餐饮茶饮月度趋势")

    # 3. 酒店周度跟踪（同时修复 BUG-07：确保来源非空）
    if "酒店周度跟踪" in wb.sheetnames and "hotels" in mods:
        ws = wb["酒店周度跟踪"]
        mod = mods["hotels"]
        latest_src = "酒店行业周度数据库（手工维护）"
        for row in ws.iter_rows(min_row=2, values_only=True):
            mid = str(row[0] or "").strip()
            if not mid or mid.startswith("#"):
                continue
            val, prev_val = safe_float(row[3]), safe_float(row[4])
            dt, src = str(row[5] or "").strip(), str(row[6] or "").strip()
            m = metric_by_id(mod, mid)
            if not m or val is None:
                continue
            set_metric_change(m, val, dt or m["data_date"], prev_val, "上周", pct_mode=False)
            m["source"] = src or latest_src
            if src:
                latest_src = src
            if "revpar_yoy" in mid and not mid.endswith("_2024"):
                if val > 0:
                    m["signal"], m["signal_label"] = "positive", "利好"
                elif val < 0:
                    m["signal"], m["signal_label"] = "negative", "利空"
                else:
                    m["signal"], m["signal_label"] = "neutral", "中性"
        mod["source"] = latest_src
        nat = metric_by_id(mod, "hotel_national_revpar_yoy")
        if nat and nat.get("value") is not None:
            mod["signal"] = nat["signal"]
            mod["signal_label"] = nat["signal_label"]
        merged_sheets.append("酒店周度跟踪")

    # 4. 量贩零食门店数
    if "量贩零食门店数" in wb.sheetnames and "snack_stores" in mods:
        ws = wb["量贩零食门店数"]
        mod = mods["snack_stores"]
        grouped = {}
        for row in ws.iter_rows(min_row=2, values_only=True):
            mid = str(row[0] or "").strip()
            if not mid or mid.startswith("#"):
                continue
            dt, val = str(row[3] or "").strip(), safe_float(row[4])
            in_chart = str(row[5] or "Y").strip().upper() == "Y"
            src = str(row[6] or "").strip()
            if dt and val is not None:
                grouped.setdefault(mid, []).append((dt, val, in_chart, src))
        latest_dates = []
        for mid, items in grouped.items():
            items.sort(key=lambda x: x[0])
            dt, val, _, src = items[-1]
            prev_dt, prev_val = (items[-2][0], items[-2][1]) if len(items) >= 2 else (None, None)
            m = metric_by_id(mod, mid)
            if m:
                set_metric_change(m, val, dt, prev_val, prev_dt)
                if src:
                    m["source"] = src
                latest_dates.append(dt)
            s = series_by_id(mod, mid)
            if s:
                s["points"] = [{"label": x[0], "values": {"stores": x[1]}} for x in items if x[2]]
        if latest_dates:
            mod["as_of"] = max(latest_dates)
        merged_sheets.append("量贩零食门店数")

    # 5. 生鲜乳与生猪周报
    if "生鲜乳与生猪周报" in wb.sheetnames:
        ws = wb["生鲜乳与生猪周报"]
        milk_rows, hog_rows = [], []
        for row in ws.iter_rows(min_row=2, values_only=True):
            kind = str(row[0] or "").strip().lower()
            dt, v1, v2 = str(row[1] or "").strip(), safe_float(row[2]), safe_float(row[3])
            src = str(row[4] or "").strip()
            if kind == "raw_milk" and dt and v1 is not None:
                milk_rows.append((dt, v1, src))
            elif kind == "hog" and dt and v1 is not None:
                hog_rows.append((dt, v1, v2, src))
        if milk_rows and "cost_raw_milk" in mods:
            milk_rows.sort(key=lambda x: x[0])
            mod = mods["cost_raw_milk"]
            dt, val, src = milk_rows[-1]
            pdt, pval = (milk_rows[-2][0], milk_rows[-2][1]) if len(milk_rows) >= 2 else (None, None)
            m = metric_by_id(mod, "cost_raw_milk_price")
            if m:
                set_metric_change(m, val, dt, pval, pdt)
                if src:
                    m["source"] = src
                    mod["source"] = src
                if pval is not None:
                    sig = "positive" if val < pval else ("negative" if val > pval else "neutral")
                    lbl = {"positive": "利好", "negative": "利空", "neutral": "中性"}[sig]
                    m["signal"], m["signal_label"] = sig, lbl
                    mod["signal"], mod["signal_label"] = sig, lbl
                    pct = (val - pval) / pval * 100.0
                    verb = "下降" if val < pval else ("上涨" if val > pval else "持平")
                    m["signal_basis"] = f"{dt} 当周均价 {val:.2f} 元/公斤，较前周（{pdt}）{pval:.2f} 元/公斤{verb} {abs(pct):.2f}%；成本{verb}，{lbl}乳制品。"
                    mod["signal_basis"] = m["signal_basis"]
                    mod["summary"] = f"农业农村部主产省(区)生鲜乳 {dt} 当周均价 {val:.2f} 元/公斤，较前周{verb} {abs(pct):.2f}%，{lbl}乳制品。"
            mod["as_of"] = dt
            s = series_by_id(mod, "series_raw_milk")
            if s:
                s["points"] = [{"label": x[0], "values": {"raw_milk": x[1]}} for x in milk_rows[-12:]]
        if hog_rows and "cost_hog" in mods:
            hog_rows.sort(key=lambda x: x[0])
            mod = mods["cost_hog"]
            dt, v1, v2, src = hog_rows[-1]
            pdt, pv1, pv2 = (hog_rows[-2][0], hog_rows[-2][1], hog_rows[-2][2]) if len(hog_rows) >= 2 else (None, None, None)
            m1 = metric_by_id(mod, "cost_hog_spot_price")
            if m1:
                set_metric_change(m1, v1, dt, pv1, pdt)
                if pv1 is not None:
                    sig = "positive" if v1 < pv1 else ("negative" if v1 > pv1 else "neutral")
                    lbl = {"positive": "利好", "negative": "利空", "neutral": "中性"}[sig]
                    m1["signal"], m1["signal_label"] = sig, lbl
                    mod["signal"], mod["signal_label"] = sig, lbl
                    pct = (v1 - pv1) / pv1 * 100.0
                    verb = "下降" if v1 < pv1 else ("上涨" if v1 > pv1 else "持平")
                    m1["signal_basis"] = f"{dt} 当周生猪平均收购价 {v1:.2f} 元/公斤，较前周（{pdt}）{pv1:.2f} 元/公斤{verb} {abs(pct):.2f}%；{lbl}餐饮和肉制品。"
                    mod["signal_basis"] = m1["signal_basis"]
                    mod["summary"] = f"农业农村部 {dt} 当周生猪平均收购价 {v1:.2f} 元/公斤，较前周{verb} {abs(pct):.2f}%，{lbl}餐饮和肉制品。"
            m2 = metric_by_id(mod, "cost_hog_wholesale_price")
            if m2 and v2 is not None:
                set_metric_change(m2, v2, dt, pv2, pdt)
                if pv2 is not None:
                    sig2 = "positive" if v2 < pv2 else ("negative" if v2 > pv2 else "neutral")
                    m2["signal"], m2["signal_label"] = sig2, {"positive": "利好", "negative": "利空", "neutral": "中性"}[sig2]
            mod["as_of"] = dt
            s = series_by_id(mod, "series_hog_spot")
            if s:
                s["points"] = [{"label": x[0], "values": {"hog_spot": x[1], "hog_wholesale": x[2]}} for x in hog_rows[-12:]]
        merged_sheets.append("生鲜乳与生猪周报")

    # 6. 任意指标手工覆盖
    if "任意指标手工覆盖" in wb.sheetnames:
        ws = wb["任意指标手工覆盖"]
        ov_cnt = 0
        for row in ws.iter_rows(min_row=2, values_only=True):
            mod_id = str(row[0] or "").strip()
            mid = str(row[1] or "").strip()
            val = safe_float(row[2])
            if not mod_id or mod_id.startswith("#") or not mid or val is None:
                continue
            if mod_id in mods:
                m = metric_by_id(mods[mod_id], mid)
                if m:
                    prev_v, prev_d = m.get("value"), m.get("data_date")
                    new_d = str(row[3] or "").strip() or prev_d
                    set_metric_change(m, val, new_d, prev_v, prev_d)
                    if row[4]:
                        m["source"] = str(row[4]).strip()
                    if row[5]:
                        m["note"] = str(row[5]).strip()
                    ov_cnt += 1
        if ov_cnt:
            merged_sheets.append(f"任意指标覆盖({ov_cnt}项)")

    logs.append({"source": "manual_data.xlsx", "status": "ok", "detail": "已合并工作表：" + "、".join(merged_sheets)})


# ==============================================================================
# 主采集与整合管线
# ==============================================================================

def apply_cost_future_update(mod, metric_id, series_id, series_key, rows, sector_name, unit="元/吨", label_prefix=""):
    if not rows or len(rows) < 2:
        return False
    latest, prev = rows[-1], rows[-2]
    val, pval = latest["value"], prev["value"]
    dt, pdt = latest["date"], prev["date"]
    m = metric_by_id(mod, metric_id)
    if not m:
        return False
    set_metric_change(m, val, dt, pval, pdt)
    # 成本反转信号：下跌=利好(positive)，上涨=利空(negative)
    if val < pval:
        sig, lbl, verb = "positive", "利好", "下降"
    elif val > pval:
        sig, lbl, verb = "negative", "利空", "上涨"
    else:
        sig, lbl, verb = "neutral", "中性", "持平"
    pct = (val - pval) / pval * 100.0 if pval else 0.0
    m["signal"], m["signal_label"] = sig, lbl
    m["signal_basis"] = f"{dt} 结算/收盘价 {val:.2f}{unit}，较上一交易日（{pdt}，{pval:.2f}{unit}）{verb} {abs(pct):.2f}%；成本{verb}，{lbl}{sector_name}。"
    s = series_by_id(mod, series_id)
    if s:
        s["points"] = [{"label": x["date"], "values": {series_key: x["value"]}} for x in rows[-20:]]
    return True


def run_fetch():
    os.makedirs(DATA_DIR, exist_ok=True)
    if not os.path.exists(BASELINE_PATH):
        raise FileNotFoundError(f"缺少基线数据文件: {BASELINE_PATH}")

    with open(BASELINE_PATH, "r", encoding="utf-8") as f:
        data = json.load(f)

    mods = {m["id"]: m for m in data["modules"]}
    logs = []

    # 先清理基线中“同日同值误标 has_previous=True”的历史脏标记（修复 BUG-05）
    for mod in data["modules"]:
        # 统一中文频率（修复 BUG-08）
        freq_map = {"monthly": "月度", "weekly": "每周", "daily": "每日", "quarterly": "季度"}
        if str(mod.get("frequency", "")).lower() in freq_map:
            mod["frequency"] = freq_map[str(mod["frequency"]).lower()]
        for m in mod.get("metrics", []):
            if m.get("has_previous") and m.get("previous_data_date") == m.get("data_date") and m.get("change") == 0:
                m["has_previous"] = False
                m["previous_value"] = None
                m["previous_data_date"] = None
                m["change"] = None
                m["change_pct"] = None

    # 并发拉取所有免费公开接口
    tasks = {
        "chinabond": fetch_eastmoney_chinabond,
        "cpi": fetch_eastmoney_cpi,
        "ppi": fetch_eastmoney_ppi,
        "retail": fetch_eastmoney_retail,
        "exports": fetch_eastmoney_exports,
        "fed_rate": fetch_eastmoney_fed_rate,
        "gold_gc": lambda: fetch_sina_global_future("GC"),
        "brent_oil": lambda: fetch_sina_global_future("OIL"),
        "wti_cl": lambda: fetch_sina_global_future("CL"),
        "fx_usdcny": fetch_sina_fx_usdcny,
        "fut_sc": lambda: fetch_sina_inner_future("SC0"),
        "fut_pr": lambda: fetch_sina_inner_future("PR0"),
        "fut_a": lambda: fetch_sina_inner_future("A0"),
        "fut_b": lambda: fetch_sina_inner_future("B0"),
        "fut_sr": lambda: fetch_sina_inner_future("SR0"),
        "fut_lh": lambda: fetch_sina_inner_future("LH0"),
        "fut_cu": lambda: fetch_sina_inner_future("CU0"),
        "fut_al": lambda: fetch_sina_inner_future("AL0"),
        "cs_930955": lambda: fetch_csindex_indicator("930955"),
        "cs_000932_ind": lambda: fetch_csindex_indicator("000932"),
        "cs_000932_perf": lambda: fetch_csindex_perf("000932"),
        "sw1": fetch_sw1_current,
        "sse_etf": fetch_sse_etf_shares,
    }

    fetched = {}
    with concurrent.futures.ThreadPoolExecutor(max_workers=10) as pool:
        futs = {pool.submit(fn): name for name, fn in tasks.items()}
        for fut in concurrent.futures.as_completed(futs):
            name = futs[fut]
            try:
                res = fut.result()
                fetched[name] = res
                cnt = len(res) if hasattr(res, "__len__") else 1
                logs.append({"source": name, "status": "ok", "detail": f"获取成功（{cnt}条）"})
            except Exception as exc:
                fetched[name] = None
                logs.append({"source": name, "status": "fallback", "detail": f"拉取失败，已保留基线数据: {exc}"})

    # --- 1. 国债收益率 (treasury_yields) ---
    cb_rows = fetched.get("chinabond") or []
    if len(cb_rows) >= 2 and "treasury_yields" in mods:
        mod = mods["treasury_yields"]
        lat, prv = cb_rows[-1], cb_rows[-2]
        m10 = metric_by_id(mod, "treasury_10y")
        m30 = metric_by_id(mod, "treasury_30y")
        m_low = metric_by_id(mod, "treasury_10y_new_low_flag")
        if m10:
            set_metric_change(m10, lat["y10"], lat["date"], prv["y10"], prv["date"], pct_mode=False)
            sig = "positive" if lat["y10"] < 1.5 else "neutral"
            lbl = "利好" if sig == "positive" else "中性"
            m10["signal"], m10["signal_label"] = sig, lbl
            # 区间最低（基线 2002-01-04 至 2026-12-23 最低 1.4908%）
            is_new_low = 1 if lat["y10"] < 1.4908 else 0
            low_txt = "创所查区间新低" if is_new_low else "未创所查区间新低"
            m10["signal_basis"] = f"最新10年期收益率 {lat['y10']:.4f}%（{lat['date']}），{'低于' if sig == 'positive' else '不低于'}1.5%阈值。{low_txt}。"
            m10["source"] = "中国债券信息网（中债国债到期收益率 / 东方财富实时）"
            mod["signal"], mod["signal_label"], mod["signal_basis"] = sig, lbl, m10["signal_basis"]
            if m_low:
                m_low["value"] = is_new_low
                m_low["data_date"] = lat["date"]
        if m30 and lat.get("y30") is not None:
            set_metric_change(m30, lat["y30"], lat["date"], prv.get("y30"), prv["date"], pct_mode=False)
            m30["source"] = "中国债券信息网（中债国债到期收益率 / 东方财富实时）"
        mod["as_of"] = lat["date"]
        mod["summary"] = f"10年期 {lat['y10']:.4f}%（{lat['date']}），{'创' if lat['y10'] < 1.4908 else '未创'}所查区间新低；30年期 {lat['y30']:.4f}%。"
        s = series_by_id(mod, "treasury_10y_30d")
        if s:
            s["points"] = [{"label": r["date"], "values": {"treasury_10y": r["y10"]}} for r in cb_rows[-30:]]

    # --- 2. 物价 (prices: CPI / PPI / PPI-CPI 剪刀差) ---
    cpi_rows = fetched.get("cpi") or []
    ppi_rows = fetched.get("ppi") or []
    if cpi_rows and ppi_rows and "prices" in mods:
        mod = mods["prices"]
        cpi_map = {r["ym"]: r["cpi"] for r in cpi_rows}
        ppi_map = {r["ym"]: r["ppi"] for r in ppi_rows}
        common_yms = sorted(set(cpi_map.keys()) & set(ppi_map.keys()))
        if len(common_yms) >= 2:
            ym_cur, ym_prv = common_yms[-1], common_yms[-2]
            c_cur, c_prv = cpi_map[ym_cur], cpi_map[ym_prv]
            p_cur, p_prv = ppi_map[ym_cur], ppi_map[ym_prv]
            d_cur, d_prv = round(p_cur - c_cur, 2), round(p_prv - c_prv, 2)
            set_metric_change(metric_by_id(mod, "cpi_yoy"), c_cur, ym_cur, c_prv, ym_prv, pct_mode=False)
            set_metric_change(metric_by_id(mod, "ppi_yoy"), p_cur, ym_cur, p_prv, ym_prv, pct_mode=False)
            ms = metric_by_id(mod, "ppi_cpi_spread")
            set_metric_change(ms, d_cur, ym_cur, d_prv, ym_prv, pct_mode=False)
            abs_cur, abs_prv = abs(d_cur), abs(d_prv)
            if abs_cur < abs_prv:
                sig, lbl, verb = "positive", "利好", f"收窄 {abs_prv - abs_cur:.2f}"
            elif abs_cur > abs_prv:
                sig, lbl, verb = "negative", "利空", f"扩大 {abs_cur - abs_prv:.2f}"
            else:
                sig, lbl, verb = "neutral", "中性", "持平"
            ms["signal"], ms["signal_label"] = sig, lbl
            ms["signal_basis"] = f"本月（{ym_cur}）PPI−CPI 差值 {d_cur:+.2f} 个百分点，上月（{ym_prv}）{d_prv:+.2f} 个百分点；绝对值由 {abs_prv:.2f} 变为 {abs_cur:.2f}（{verb}）。"
            mod["as_of"] = ym_cur
            mod["signal"], mod["signal_label"], mod["signal_basis"] = sig, lbl, ms["signal_basis"]
            mod["summary"] = f"CPI 同比 {c_cur}%、PPI 同比 {p_cur}%（{ym_cur}），PPI−CPI 差值 {d_cur:+.2f} 个百分点，较上月绝对值{verb.split()[0]}。"
            s = series_by_id(mod, "prices_trend")
            if s:
                s["points"] = [
                    {"label": ym, "values": {"cpi": cpi_map[ym], "ppi": ppi_map[ym], "diff": round(ppi_map[ym] - cpi_map[ym], 2)}}
                    for ym in common_yms[-14:]
                ]

    # --- 3. 社零总额 (retail_sales) ---
    ret_rows = fetched.get("retail") or []
    if len(ret_rows) >= 2 and "retail_sales" in mods:
        mod = mods["retail_sales"]
        lat, prv = ret_rows[-1], ret_rows[-2]
        m = metric_by_id(mod, "retail_total_yoy")
        if m:
            set_metric_change(m, lat["yoy"], lat["ym"], prv["yoy"], prv["ym"], pct_mode=False)
            mod["as_of"] = lat["ym"]
            mod["summary"] = f"社会消费品零售总额当月同比 {lat['yoy']}%（{lat['ym']}），较上月（{prv['ym']}，{prv['yoy']}%）变动 {lat['yoy'] - prv['yoy']:+.1f} 个百分点。"

    # --- 4. 出口 (exports) ---
    exp_rows = fetched.get("exports") or []
    if len(exp_rows) >= 2 and "exports" in mods:
        mod = mods["exports"]
        lat, prv = exp_rows[-1], exp_rows[-2]
        m = metric_by_id(mod, "exports_usd_yoy")
        if m:
            set_metric_change(m, lat["yoy"], lat["ym"], prv["yoy"], prv["ym"], pct_mode=False)
            mod["as_of"] = lat["ym"]
            mod["summary"] = f"出口金额当月同比（美元计价）{lat['yoy']}%（{lat['ym']}），较上月变动 {lat['yoy'] - prv['yoy']:+.1f} 个百分点。"

    # --- 5. 美联储政策利率 (fed_rate) ---
    fed = fetched.get("fed_rate")
    if fed and fed.get("upper") and fed.get("lower") and "fed_rate" in mods:
        mod = mods["fed_rate"]
        ud, uv = fed["upper"]
        ld, lv = fed["lower"]
        metric_by_id(mod, "fed_upper")["value"] = uv
        metric_by_id(mod, "fed_lower")["value"] = lv
        latest_d = max(ud, ld)
        if latest_d > str(mod.get("as_of", "")):
            mod["as_of"] = latest_d
            metric_by_id(mod, "fed_upper")["data_date"] = latest_d
            metric_by_id(mod, "fed_lower")["data_date"] = latest_d
        mod["summary"] = f"联邦基金目标利率区间 {lv}%–{uv}%（最新更新期 {mod['as_of']}）。"

    # --- 6. 国际金价 (gold_price) ---
    gc_rows = fetched.get("gold_gc") or []
    if len(gc_rows) >= 2 and "gold_price" in mods:
        mod = mods["gold_price"]
        lat, prv = gc_rows[-1], gc_rows[-2]
        m = metric_by_id(mod, "gold_price")
        set_metric_change(m, lat["value"], lat["date"], prv["value"], prv["date"])
        m["source"] = "COMEX 黄金期货日线（新浪财经全球期货实时）"
        mod["source"] = m["source"]
        mod["as_of"] = lat["date"]
        mod["summary"] = f"COMEX 黄金期货收盘价 {lat['value']:.1f} 美元/盎司（{lat['date']}），较上一交易日变动 {m['change_pct']:+.2f}%。"
        s = series_by_id(mod, "gold_price_30d")
        if s:
            s["points"] = [{"label": x["date"], "values": {"gold_price": x["value"]}} for x in gc_rows[-30:]]

    # --- 7. 人民币汇率 (cny_fx) ---
    fx_rows = fetched.get("fx_usdcny") or []
    if len(fx_rows) >= 2 and "cny_fx" in mods:
        mod = mods["cny_fx"]
        lat, prv = fx_rows[-1], fx_rows[-2]
        m = metric_by_id(mod, "usdcny")
        set_metric_change(m, lat["value"], lat["date"], prv["value"], prv["date"])
        m["source"] = "美元兑人民币日线（新浪财经外汇实时 USDCNY）"
        mod["source"] = m["source"]
        mod["as_of"] = lat["date"]
        mod["summary"] = f"美元兑人民币汇率 {lat['value']:.4f} 人民币/美元（{lat['date']}，USDCNY 日线收盘价），较前日变动 {m['change_pct']:+.2f}%。"
        s = series_by_id(mod, "usdcny_30d")
        if s:
            s["points"] = [{"label": x["date"], "values": {"usdcny": x["value"]}} for x in fx_rows[-30:]]

    # --- 8. 申万31个一级行业涨跌幅 (industry_ytd) ---
    sw1 = fetched.get("sw1") or {}
    if sw1 and "industry_ytd" in mods:
        mod = mods["industry_ytd"]
        today_str = datetime.date.today().strftime("%Y-%m-%d")
        # 用基线已有的 YTD 叠加最新单日涨跌幅（如今日有新交易），并赋予真实单日涨跌幅 change
        updated_cnt = 0
        for m in mod.get("metrics", []):
            code_match = re.search(r"(\d{6})", m.get("id", ""))
            if not code_match:
                continue
            code = code_match.group(1)
            if code in sw1:
                info = sw1[code]
                day_pct = info["day_pct"]
                old_ytd = safe_float(m.get("value"))
                if old_ytd is not None:
                    # 保留基线 YTD 与今日实时单日涨跌幅复合更新（仅当日期前进时）
                    if mod.get("as_of", "") < today_str and abs(day_pct) > 1e-6:
                        new_ytd = round(((1.0 + old_ytd / 100.0) * (1.0 + day_pct / 100.0) - 1.0) * 100.0, 4)
                        set_metric_change(m, new_ytd, today_str, old_ytd, mod.get("as_of"), pct_mode=False)
                    else:
                        # 至少赋予今日盘面日涨跌幅作为较上日变动
                        prev_ytd = round(((1.0 + old_ytd / 100.0) / (1.0 + day_pct / 100.0) - 1.0) * 100.0, 4)
                        set_metric_change(m, old_ytd, m.get("data_date"), prev_ytd, "前一交易日", pct_mode=False)
                    m["source"] = "申万行业指数（申万宏源研究官网实时，申万2021版）"
                    updated_cnt += 1
        if updated_cnt >= 20:
            mod["metrics"].sort(key=lambda x: safe_float(x.get("value")) or -999, reverse=True)
            for idx, m in enumerate(mod["metrics"], start=1):
                m["signal_basis"] = f"YTD排名第 {idx}/{len(mod['metrics'])}"
            if mod.get("groups"):
                mod["groups"][0]["metric_ids"] = [m["id"] for m in mod["metrics"]]
            top1, bot1 = mod["metrics"][0], mod["metrics"][-1]
            mod["source"] = "申万行业指数（申万宏源研究官网实时，申万2021版）"
            mod["as_of"] = mod["metrics"][0]["data_date"]
            mod["summary"] = f"截至 {mod['as_of']}，申万一级行业 YTD 共覆盖 {len(mod['metrics'])} 个行业。{top1['label'].replace('★ ', '').replace(' YTD涨跌幅', '')} {top1['value']:+.2f}% 居首，{bot1['label'].replace('★ ', '').replace(' YTD涨跌幅', '')} {bot1['value']:+.2f}% 居末。"

    # --- 9. 消费估值 (consumer_valuation: 000932.SH) ---
    c0932_perf = fetched.get("cs_000932_perf") or []
    c0932_ind = fetched.get("cs_000932_ind") or []
    if "consumer_valuation" in mods:
        mod = mods["consumer_valuation"]
        s = series_by_id(mod, "consumer_pb_history")
        if s and s.get("points"):
            pts = s["points"]
            last_pt = pts[-1]
            last_pb_date, last_pb = last_pt["label"], last_pt["values"]["pb"]
            # 若中证官网有更新交易日收盘价，按收盘涨跌幅递推最新 PB(LF) 并追加到 10 年历史序列
            perf_map = {r["date"]: r for r in c0932_perf}
            base_close = perf_map.get(last_pb_date, {}).get("close")
            if base_close:
                for r in c0932_perf:
                    if r["date"] > last_pb_date and r.get("close"):
                        est_pb = round(last_pb * (r["close"] / base_close), 4)
                        upsert_series_point(s, r["date"], {"pb": est_pb})
            pts = s["points"]
            cur_pt, prv_pt = pts[-1], pts[-2]
            cur_pb, prv_pb = cur_pt["values"]["pb"], prv_pt["values"]["pb"]
            all_pbs = [p["values"]["pb"] for p in pts if safe_float(p["values"].get("pb")) is not None]
            pct_rank = sum(1 for v in all_pbs if v <= cur_pb) / len(all_pbs) * 100.0
            prv_rank = sum(1 for v in all_pbs[:-1] if v <= prv_pb) / max(1, len(all_pbs) - 1) * 100.0
            sig = "positive" if pct_rank < 30 else ("negative" if pct_rank > 70 else "neutral")
            lbl = {"positive": "利好", "negative": "利空", "neutral": "中性"}[sig]
            m_pb = metric_by_id(mod, "consumer_pb")
            m_pct = metric_by_id(mod, "consumer_pb_percentile")
            set_metric_change(m_pb, cur_pb, cur_pt["label"], prv_pb, prv_pt["label"])
            set_metric_change(m_pct, pct_rank, cur_pt["label"], prv_rank, prv_pt["label"], pct_mode=False)
            basis = f"当前 PB {cur_pb:.4f} 倍，处于近10年（{len(all_pbs)}交易日）{pct_rank:.2f}% 分位"
            if c0932_ind:
                lat_ind = c0932_ind[-1]
                basis += f"；中证官网同步 PE1={lat_ind['pe1']}倍、股息率={lat_ind['dp1']}%"
            for mx in (m_pb, m_pct):
                mx["signal"], mx["signal_label"], mx["signal_basis"] = sig, lbl, basis
            mod["as_of"] = cur_pt["label"]
            mod["signal"], mod["signal_label"], mod["signal_basis"] = sig, lbl, basis
            mod["summary"] = f"截至 {cur_pt['label']}，中证主要消费指数 PB(LF) 为 {cur_pb:.4f} 倍，近10年历史分位 {pct_rank:.2f}%，按规则为{lbl}。"

    # --- 10. 股息利差 (dividend_spread: 930955 D/P1 - 中债 10Y) ---
    cs930 = fetched.get("cs_930955") or []
    if cs930 and cb_rows and "dividend_spread" in mods:
        mod = mods["dividend_spread"]
        cb_map = {r["date"]: r["y10"] for r in cb_rows}
        cs_map = {r["date"]: r["dp1"] for r in cs930 if r.get("dp1") is not None}
        common_dates = sorted(set(cb_map.keys()) & set(cs_map.keys()))
        s = series_by_id(mod, "dividend_spread_history")
        for d in common_dates:
            sp = round(cs_map[d] - cb_map[d], 4)
            if s:
                upsert_series_point(s, d, {"spread": sp, "dividend_yield": cs_map[d], "treasury_10y": cb_map[d]}, max_points=30)
        if s and len(s["points"]) >= 2:
            cur, prv = s["points"][-1], s["points"][-2]
            c_sp, p_sp = cur["values"]["spread"], prv["values"]["spread"]
            c_dy, p_dy = cur["values"]["dividend_yield"], prv["values"]["dividend_yield"]
            c_ty, p_ty = cur["values"]["treasury_10y"], prv["values"]["treasury_10y"]
            m_sp = metric_by_id(mod, "dividend_spread")
            m_dy = metric_by_id(mod, "dividend_yield")
            m_ty = metric_by_id(mod, "treasury_10y")
            set_metric_change(m_sp, c_sp, cur["label"], p_sp, prv["label"], pct_mode=False)
            set_metric_change(m_dy, c_dy, cur["label"], p_dy, prv["label"], pct_mode=False)
            set_metric_change(m_ty, c_ty, cur["label"], p_ty, prv["label"], pct_mode=False)
            sig = "positive" if c_sp > 3.0 else "neutral"
            lbl = "利好" if sig == "positive" else "中性"
            basis = f"截至 {cur['label']}：红利低波100股息率 {c_dy:.2f}% − 中债10年期国债收益率 {c_ty:.4f}% = {c_sp:.4f} 个百分点"
            m_sp["signal"], m_sp["signal_label"], m_sp["signal_basis"] = sig, lbl, basis
            m_dy["source"] = "中证指数有限公司官方每日指标（930955indicator.xls）"
            m_ty["source"] = "中国债券信息网（中债国债到期收益率 / 东方财富实时）"
            mod["as_of"] = cur["label"]
            mod["signal"], mod["signal_label"], mod["signal_basis"] = sig, lbl, basis
            mod["summary"] = f"截至 {cur['label']}，红利低波100股息率 {c_dy:.2f}% − 中债10年期国债收益率 {c_ty:.2f}% = {c_sp:.2f} 个百分点，按默认阈值 3.0 为{lbl}。"

    # --- 11. 消费 ETF 资金 (consumer_etf_flow) ---
    sse_etf = fetched.get("sse_etf") or {}
    if "consumer_etf_flow" in mods:
        mod = mods["consumer_etf_flow"]
        s = series_by_id(mod, "consumer_etf_total_series")
        if s and len(s["points"]) >= 2:
            cur, prv = s["points"][-1], s["points"][-2]
            m_tot = metric_by_id(mod, "etf_total_shares_change")
            if m_tot:
                set_metric_change(m_tot, cur["values"]["total_change"], cur["label"], prv["values"]["total_change"], prv["label"], pct_mode=False)
            if sse_etf:
                note_extra = "上交所最新披露总份额：" + "、".join(
                    f"{k}({v['date']}): {v['shares_yi']}亿份" for k, v in sse_etf.items()
                )
                notes = mod.setdefault("notes", [])
                notes = [n for n in notes if not n.startswith("上交所最新披露总份额")]
                notes.append(note_extra)
                mod["notes"] = notes

    # --- 12. 成本跟踪 8 大模块（期货实时更新 + BUG-09 敏感板块校正） ---
    # 12a. 原油（布伦特 + WTI + INE原油）
    if "cost_crude_oil" in mods:
        mod = mods["cost_crude_oil"]
        crude_sector = "航空、快递物流、塑料包装、化纤纺服"
        # 校正文案中的敏感板块（修复 BUG-09）
        for m in mod.get("metrics", []):
            m["label"] = m["label"].replace("敏感板块：家电", f"敏感板块：{crude_sector}")
        mod["notes"] = [n.replace("敏感板块：家电；成本下跌利好家电，上涨利空家电。", f"敏感板块：{crude_sector}；成本下跌利好，上涨利空。") for n in mod.get("notes", [])]
        ok_b = apply_cost_future_update(mod, "cost_crude_brent", "series_crude_brent", "BZUSD", fetched.get("brent_oil"), crude_sector, "美元/桶")
        ok_w = apply_cost_future_update(mod, "cost_crude_wti", "series_crude_wti", "CLUSD", fetched.get("wti_cl"), crude_sector, "美元/桶")
        ok_s = apply_cost_future_update(mod, "cost_crude_sc", "series_crude_sc", "SC", fetched.get("fut_sc"), crude_sector, "元/桶")
        if ok_b or ok_s:
            mb = metric_by_id(mod, "cost_crude_brent")
            ms = metric_by_id(mod, "cost_crude_sc")
            mod["as_of"] = max(x["data_date"] for x in [mb, ms] if x and x.get("data_date"))
            mod["signal"], mod["signal_label"], mod["signal_basis"] = mb["signal"], mb["signal_label"], mb["signal_basis"]
            mod["source"] = "新浪财经国际期货（布伦特OIL/WTI CL）与上海国际能源交易中心（INE SC0）"
            mod["summary"] = f"布伦特近月 {mb['data_date']} 收盘 {mb['value']:.2f} 美元/桶；INE原油主力 {ms['data_date']} 结算 {ms['value']:.2f} 元/桶；综合判定{mod['signal_label']}{crude_sector}。"

    # 12b–12g. 国内 6 大商品期货模块（PET / 大豆 / 白糖 / 铜 / 铝 + 生猪期货参考）
    domestic_specs = [
        ("cost_pet", "cost_pet_pr", "series_cost_pet_pr", "PR", "fut_pr", "饮料和瓶装水", "郑商所瓶片期货主力"),
        ("cost_sugar", "cost_sugar_sr", "series_cost_sugar_sr", "SR", "fut_sr", "饮料和烘焙", "郑商所白糖期货主力"),
        ("cost_copper", "cost_copper_cu", "series_cost_copper_cu", "CU", "fut_cu", "家电", "上期所铜期货主力"),
        ("cost_aluminum", "cost_aluminum_al", "series_cost_aluminum_al", "AL", "fut_al", "家电", "上期所铝期货主力"),
    ]
    for mod_id, mid, sid, skey, fkey, sector, title_prefix in domestic_specs:
        if mod_id in mods and fetched.get(fkey):
            mod = mods[mod_id]
            if apply_cost_future_update(mod, mid, sid, skey, fetched[fkey], sector, "元/吨"):
                m = metric_by_id(mod, mid)
                m["source"] = f"新浪财经国内期货主力连续（{skey}0 实时）"
                mod["source"] = m["source"]
                mod["as_of"] = m["data_date"]
                mod["signal"], mod["signal_label"], mod["signal_basis"] = m["signal"], m["signal_label"], m["signal_basis"]
                mod["summary"] = f"{title_prefix} {m['data_date']} 结算价 {m['value']:.0f} 元/吨（较前日 {m['change_pct']:+.2f}%），{m['signal_label']}{sector}。"

    if "cost_soybean" in mods:
        mod = mods["cost_soybean"]
        ok_a = apply_cost_future_update(mod, "cost_soybean_a", "series_cost_soybean_a", "A", fetched.get("fut_a"), "调味品和酱油", "元/吨")
        ok_b = apply_cost_future_update(mod, "cost_soybean_b", "series_cost_soybean_b", "B", fetched.get("fut_b"), "调味品和酱油", "元/吨")
        if ok_a or ok_b:
            ma, mb = metric_by_id(mod, "cost_soybean_a"), metric_by_id(mod, "cost_soybean_b")
            for mx, sym in ((ma, "A0"), (mb, "B0")):
                mx["source"] = f"大连商品交易所（新浪财经期货主力连续 {sym} 实时）"
            mod["source"] = "大连商品交易所（新浪财经期货主力连续 A0/B0 实时）"
            mod["as_of"] = ma["data_date"]
            mod["signal"], mod["signal_label"], mod["signal_basis"] = ma["signal"], ma["signal_label"], ma["signal_basis"]
            mod["summary"] = f"黄大豆1号主力结算价 {ma['value']:.0f} 元/吨（{ma['change_pct']:+.2f}%），黄大豆2号 {mb['value']:.0f} 元/吨（{mb['change_pct']:+.2f}%），{ma['signal_label']}调味品和酱油。"

    if "cost_hog" in mods and fetched.get("fut_lh"):
        mod = mods["cost_hog"]
        if apply_cost_future_update(mod, "cost_hog_futures", "series_hog_futures", "LH", fetched["fut_lh"], "餐饮和肉制品", "元/吨"):
            metric_by_id(mod, "cost_hog_futures")["source"] = "大连商品交易所（新浪财经期货主力连续 LH0 实时）"

    # --- 13. 合并手工底稿 Excel (manual_data.xlsx) ---
    merge_manual_excel(mods, logs)

    # --- 14. 兜底修复酒店模块来源（BUG-07） ---
    if "hotels" in mods and not mods["hotels"].get("source"):
        mods["hotels"]["source"] = "酒店行业周度数据库（手工维护）"
        for m in mods["hotels"].get("metrics", []):
            if not m.get("source"):
                m["source"] = mods["hotels"]["source"]

    # --- 15. 汇总全局元信息 ---
    now_iso = datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=8))).isoformat(timespec="seconds")
    latest_date = ""
    ok_cnt = partial_cnt = unavail_cnt = 0
    for mod in data["modules"]:
        st = mod.get("status")
        if st == "ok":
            ok_cnt += 1
        elif st == "partial":
            partial_cnt += 1
        else:
            unavail_cnt += 1
        for m in mod.get("metrics", []):
            d = str(m.get("data_date") or "")
            if re.match(r"^\d{4}-\d{2}-\d{2}$", d) and d > latest_date:
                latest_date = d

    data["generated_at"] = now_iso
    data["meta"] = {
        "generated_at": now_iso,
        "latest_data_date": latest_date or datetime.date.today().strftime("%Y-%m-%d"),
        "module_count": len(data["modules"]),
        "ok_count": ok_cnt,
        "partial_count": partial_cnt,
        "unavailable_count": unavail_cnt,
        "live_sources_ok": sum(1 for x in logs if x["status"] == "ok"),
        "live_sources_total": len(logs),
    }

    # 原子写入 data/dashboard_data.json，并同步镜像到 web/data/dashboard_data.json 供纯静态托管直接读取
    os.makedirs(WEB_DATA_DIR, exist_ok=True)
    tmp_path = OUTPUT_PATH + ".tmp"
    with open(tmp_path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False)
    os.replace(tmp_path, OUTPUT_PATH)

    web_tmp = WEB_OUTPUT_PATH + ".tmp"
    with open(web_tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False)
    os.replace(web_tmp, WEB_OUTPUT_PATH)

    summary_log = {
        "generated_at": now_iso,
        "latest_data_date": data["meta"]["latest_data_date"],
        "ok_sources": data["meta"]["live_sources_ok"],
        "total_sources": data["meta"]["live_sources_total"],
        "items": logs,
    }
    with open(LOG_PATH, "w", encoding="utf-8") as f:
        json.dump(summary_log, f, ensure_ascii=False, indent=2)

    print(f"[采集完成] {now_iso} | 数据最晚日期: {data['meta']['latest_data_date']} | 接口成功: {summary_log['ok_sources']}/{summary_log['total_sources']}")
    for item in logs:
        mark = "OK " if item["status"] == "ok" else "FBK"
        print(f"  [{mark}] {item['source']:18s} - {item['detail']}")
    return summary_log


if __name__ == "__main__":
    try:
        run_fetch()
    except Exception:
        traceback.print_exc()
        sys.exit(1)
